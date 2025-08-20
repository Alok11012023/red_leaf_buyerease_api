Namespace BuyerEaseBH

    Partial Class FormConfigAttentions
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public dsFormContent As DataSet
        Public dtFormContent As DataTable

        Public strOptionID, sC1Win, sPostActionButton, strUserID, strFormID, strFormDs As String
        Public intOpenMode As Integer
        Public IsSystem As Boolean

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(FormConfigAttentions))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strFormID = Trim(Request("FormID"))
            strUserID = Trim(Request("UserID"))

            intOpenMode = Val(Request("OpenMode"))
            IsSystem = Trim(strUserID) = ""
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' --- Load Form Contents ----------------------------------------------------
            If Not LoadFormConfig() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            If dtFormContent.Rows.Count > 0 Then strFormDs = Trim(dtFormContent.Rows(0).Item("FormDs"))
            '----------------------------------------------------------------------------
            Me.Title = strFormDs
        End Sub

        Protected Sub Page_PreRender(ByVal sender As System.Object, ByVal e As EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Attention Config "
        Public Function LoadFormConfig() As Boolean
            Dim strView, strQry As String

            strView = "Select sys.FormID, sys.FormDs, sys.ContentID, sys.OptionID, " & _
                " ISNULL(opt.OptionName,sys.ContentDs) As ContentDs, "
            If IsSystem Then
                strView &= " ISNULL(DefUr.ShowNoShow,sys.ShowNoShow) As ShowNoShow, " & _
                    " ISNULL(DefUr.SeqNo,sys.SeqNo) As SeqNo "
            Else
                strView &= " ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow, " & _
                    " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo "
            End If
            strView &= " From sysFormConfig sys " & _
                " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID " & _
                "           And DefUr.pUserID is null "
            If IsSystem Then
            Else
                strView &= " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID " & _
                    "           And ur.pUserID = '" & Trim(strUserID) & "' " & _
                    " Left Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & Trim(strUserID) & "' "
            End If
            strView &= " Left Join OptionTable opt on opt.OptionID = sys.OptionID " & _
                " Where sys.FormID = '" & Trim(Replace(strFormID, "'", "''")) & "' " & _
                "       And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 "

            strQry = "Select sys.FormID, sys.FormDs, sys.ContentID, sys.OptionID, sys.ContentDs, sys.ShowNoShow, sys.SeqNo  " & _
                " From (" & strView & ") sys " & _
                " Where 1=1 " & _
                " Order by SeqNo, sys.ContentID "
            dsFormContent = CommonFxn.GetData(strQry)
            dtFormContent = dsFormContent.Tables(0)

            Return dtFormContent.Rows.Count > 0
        End Function
        Public Sub DisplayContents()
            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='100%'>")

            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class=" & IIf(intOpenMode <> 1, "GroupHead", "silver Bold") & " style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;" & strFormDs & "&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>&nbsp;")
            If Not IsSystem Then
                Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & Trim(sC1Win) & Chr(34) & ")' tabindex='94' />&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Form Data ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderBottomSilver '>")
            Response.Write("<table name='FormConfigAttentions_Table' id='FormConfigAttentions_Table' width='100%' font='Arial' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' class='BorderRightSilver BorderBottomSilver'>")
            Response.Write("<span class='NinePX'><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigAttentions_Shuffle_Top' name='btnFormConfigAttentions_Shuffle_Top' onclick='FormConfigAttentions_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigAttentions_Shuffle_Up' name='btnFormConfigAttentions_Shuffle_Up' onclick='FormConfigAttentions_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigAttentions_Shuffle_Dn' name='btnFormConfigAttentions_Shuffle_Dn' onclick='FormConfigAttentions_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigAttentions_Shuffle_Last' name='btnFormConfigAttentions_Shuffle_Last' onclick='FormConfigAttentions_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigAttentions_Shuffle_MoveTo' name='btnFormConfigAttentions_Shuffle_MoveTo' onclick='FormConfigAttentions_ShuffleRow(0)' value='Move To' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")

            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Save Option ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='left' valign='top' class=''>")
            Response.Write("<input type='button' name='btnReset' id='btnReset' value='Load Defaults' class='InputButtonBorder XXSmall' style='WIDTH: 120px; HEIGHT: 20px' onclick='FormConfigAttentions_ResetConfig()' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Update' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='FormConfigAttentions_SaveConfig()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Function BuildClientSideScript_FormConfigAttentions() As String
            Dim strSomeScript, strContentDs, strShowNoShow, strContentID, strCriteriaHTML As String
            Dim intLoopCount As Integer
            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("FormConfigAttentionsJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/Scripts/FormConfigAttentions.js")
            strSomeScript &= "FormConfigAttentions_setVars(2, " & CommonFxn.User.ScreenType & ",'" & strFormID & "','" & strUserID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data -------------------------------------------
            For intLoopCount = 0 To dtFormContent.Rows.Count - 1
                strContentDs = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("ContentDs")), "'", "&#39;")
                strShowNoShow = Format(dtFormContent.Rows(intLoopCount).Item("ShowNoShow"), "0")
                strContentID = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("ContentID")), "'", "&#39;")
                strCriteriaHTML = Replace(Trim(LoadCriteriaContent(dtFormContent.Rows(intLoopCount).Item("ContentID"))), "'", "##SNGLQUOTE##")

                strSomeScript &= "FormConfigAttentions_addItem('" & strContentDs & "', '" & strShowNoShow & "', '" & strContentID & "', '" & strCriteriaHTML & "');" & vbNewLine
            Next
            ' --------------------------------------------------------            

            '---------- Fetch Crtieria Content -----------------------
            strSomeScript &= "function GetUserConfigSettings(jContentID) {" & vbNewLine
            strSomeScript &= "   var iCS, strSave='', jRtnVal, hdObjID, hdObjType, hdObjVal, hdObjVal1, hdObjVal2, hdObjVal3;" & vbNewLine
            strSomeScript &= "	hdObjID   = eval('document.all.hdObjID'   + jContentID + '');" & vbNewLine
            strSomeScript &= "   hdObjType = eval('document.all.hdObjType' + jContentID + '');" & vbNewLine
            strSomeScript &= "   hdObjVal  = eval('document.all.hdObjVal'  + jContentID + '');" & vbNewLine
            strSomeScript &= "   hdObjVal1 = eval('document.all.hdObjVal1' + jContentID + '');" & vbNewLine
            strSomeScript &= "   hdObjVal2 = eval('document.all.hdObjVal2' + jContentID + '');" & vbNewLine
            strSomeScript &= "   hdObjVal3 = eval('document.all.hdObjVal3' + jContentID + '');" & vbNewLine
            strSomeScript &= "	if(hdObjID == null) return '';" & vbNewLine
            strSomeScript &= "   if (hdObjID.length == null) {" & vbNewLine
            strSomeScript &= "       strSave = hdObjID.value + '~' + hdObjType.value" & vbNewLine
            strSomeScript &= "       +'~' + hdObjVal.value +'~' + hdObjVal1.value" & vbNewLine
            strSomeScript &= "       +'~' + hdObjVal2.value +'~' + hdObjVal3.value;" & vbNewLine
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "   else {	" & vbNewLine
            strSomeScript &= "       for(iCS=0; iCS<hdObjID.length; iCS++){" & vbNewLine
            strSomeScript &= "           strSave += ( IsBlank(strSave) ? '' : '|') " & vbNewLine
            strSomeScript &= "           + hdObjID[iCS].value +'~' + hdObjType[iCS].value" & vbNewLine
            strSomeScript &= "           +'~' + hdObjVal[iCS].value +'~' + hdObjVal1[iCS].value" & vbNewLine
            strSomeScript &= "           +'~' + hdObjVal2[iCS].value +'~' + hdObjVal3[iCS].value;" & vbNewLine
            strSomeScript &= "       }" & vbNewLine
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "	return strSave;" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            ' --------------------------------------------------------            

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "FormConfigAttentions_SetIndex(FormConfigAttentions_Heading_Rows);" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormContent(ByVal str0FormID As String, ByVal str0UserID As String, ByVal strSaveString As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim intSvLoop As Integer
            Dim strQry, arrSaveString(), arrSaveConfig() As String
            Dim dsSFC As DataSet

            If Trim(strSaveString) = "" Then Return ""
            arrSaveString = Split(strSaveString, "!~|")
            If IsNothing(arrSaveString) Then Return ""

            If Not CommonFxn.User.LoggedIn Then Return "Session Expired"

            For intSvLoop = 0 To arrSaveString.Length - 1
                arrSaveConfig = Split(arrSaveString(intSvLoop), "|~!")
                If arrSaveConfig.Length < 4 Then ReDim Preserve arrSaveConfig(3)

                If Trim(arrSaveConfig(1)) <> "" Then
                    strQry = "Select ContentID From userFormConfig " & _
                        " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                        "       And ContentID = '" & Trim(Replace(arrSaveConfig(1), "'", "''")) & "' " & _
                        "       And pUserID " & IIf(Trim(str0UserID) = "", "is null", " = '" & Trim(str0UserID) & "'") & " "
                    dsSFC = CommonFxn.GetData(strQry)

                    If dsSFC.Tables(0).Rows.Count < 1 Then  ' Insert
                        strQry = "insert Into userFormConfig (pUserID, FormID, ContentID, ShowNoShow, SeqNo) " & _
                            " Values (" & IIf(Trim(str0UserID) = "", "null", "'" & Trim(str0UserID) & "'") & ", " & _
                            " '" & Trim(Replace(str0FormID, "'", "''")) & "', " & _
                            " '" & Trim(Replace(arrSaveConfig(1), "'", "''")) & "', " & _
                            " " & Val(arrSaveConfig(2)) & ", " & Val(arrSaveConfig(0)) & ") "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Could not insert settings for " & arrSaveConfig(1)
                    Else                                    ' Update
                        strQry = "Update userFormConfig set " & _
                            " ShowNoShow = " & Val(arrSaveConfig(2)) & ", " & _
                            " SeqNo = " & Val(arrSaveConfig(0)) & " " & _
                            " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                            "           And ContentID = '" & Trim(Replace(arrSaveConfig(1), "'", "''")) & "' " & _
                            "           And pUserID " & IIf(Trim(str0UserID) = "", "is null", " = '" & Trim(str0UserID) & "'") & " "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Could not update settings for " & arrSaveConfig(1)
                    End If
                    If Not SaveSelectionCriteriaSetting(str0FormID, str0UserID, arrSaveConfig(1), arrSaveConfig(3)) Then Return "Could not Save the Citeria for " & arrSaveConfig(1)
                End If

            Next
            Return ""
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetFormContent(ByVal str0FormID As String, ByVal strSCUserID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.ResetFormConfig(str0FormID, "ContentID like 'ATTN%'", IIf(Trim(strSCUserID) = "", "SYS", Trim(strSCUserID)))
            Return ""
        End Function

#Region " Criteria Content "
        Public Function LoadCriteriaContent(ByVal strSCContentID As String) As String
            Dim intSCLoop, intSCIdx As Integer
            Dim strQry, strDisplayString, strSCValue As String
            Dim dtObj As DataTable

            ' --- Load Content Settings ----------------------------------
            strQry = " Select sysD.FormID, sysD.ContentID, sysC.ContentDs, sysD.ObjID, sysD.ObjType, " & _
                " sysD.ObjCaption, sysD.ParamInfoPOS, sysD.AddonValue, "
            If IsSystem Then
                strQry &= " ISNULL(DefUr.ShowNoShow,sysD.ShowNoShow) As ShowNoShow, " & _
                    " ISNULL(DefUr.SeqNo,sysD.SeqNo) As SeqNo, " & _
                    " ISNULL(DefUr.DefaultValue,sysD.DefaultValue) As DefaultValue, " & _
                    " ISNULL(DefUr.DefaultValue1,sysD.DefaultValue1) As DefaultValue1, " & _
                    " ISNULL(DefUr.DefaultValue2,sysD.DefaultValue2) As DefaultValue2, " & _
                    " ISNULL(DefUr.DefaultValue3,sysD.DefaultValue3) As DefaultValue3, "
            Else
                strQry &= " ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sysD.ShowNoShow)) As ShowNoShow, " & _
                    " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sysD.SeqNo)) As SeqNo, " & _
                    " ISNULL(ur.DefaultValue,ISNULL(DefUr.DefaultValue,sysD.DefaultValue)) As DefaultValue, " & _
                    " ISNULL(ur.DefaultValue1,ISNULL(DefUr.DefaultValue1,sysD.DefaultValue1)) As DefaultValue1, " & _
                    " ISNULL(ur.DefaultValue2,ISNULL(DefUr.DefaultValue2,sysD.DefaultValue2)) As DefaultValue2, " & _
                    " ISNULL(ur.DefaultValue3,ISNULL(DefUr.DefaultValue3,sysD.DefaultValue3)) As DefaultValue3, "
            End If
            strQry &= " sysD.DefaultValue As sysDefaultValue, sysD.DefaultValue As sysDefaultValue1, " & _
                " sysD.DefaultValue As sysDefaultValue2, sysD.DefaultValue As sysDefaultValue3 " & _
                " From sysFormConfigDetail sysD " & _
                " Inner Join sysFormConfig sysC on sysC.FormID = sysD.FormID And sysC.ContentID = sysD.ContentID " & _
                " Left Join userFormConfigDetail DefUr on DefUr.FormID = sysD.FormID And DefUr.ContentID = sysD.ContentID And DefUr.ObjID = sysD.ObjID " & _
                "	            And DefUr.UserID is null "
            If Not IsSystem Then
                strQry &= " Left Join userFormConfigDetail ur on ur.FormID = sysD.FormID And ur.ContentID = sysD.ContentID  and ur.ObjID = sysD.ObjID " & _
                    "	            And ur.UserID = '" & Trim(strUserID) & "' "
            End If
            strQry &= " Where sysD.FormID = '" & Trim(strFormID) & "' And sysD.ContentID = '" & Trim(strSCContentID) & "' " & _
                " And IsSystem = " & IIf(IsSystem, 1, 0) & " "
            '-------------
            strQry = " Select sys.FormID, sys.ContentID, sys.ContentDs, sys.ObjID, sys.ObjType, sys.ObjCaption, sys.ParamInfoPOS, " & _
                " sys.ShowNoShow, sys.SeqNo, sys.AddonValue, " & _
                " DefaultValue = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue Else sys.sysDefaultValue End), " & _
                " DefaultValue1 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue1 Else sys.sysDefaultValue1 End), " & _
                " DefaultValue2 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue2 Else sys.sysDefaultValue2 End), " & _
                " DefaultValue3 = (Case When sys.ShowNoShow > 0 Then sys.DefaultValue3 Else sys.sysDefaultValue3 End) " & _
                " From (" & strQry & ") sys Where 1=1 "
            strQry &= " Order By sys.SeqNo, sys.ObjID "
            dtObj = CommonFxn.GetData(strQry).Tables(0)
            If dtObj.Rows.Count < 1 Then Return ""
            ' ------------------------------------------------------------

            ' == Display Data =========================================================================================
            intSCIdx = 0
            ' --- Put Object Rows -----------------------------------------
            strDisplayString = "<table cellpadding='1' cellspacing='0' width='400px' border='0'>"
            For intSCLoop = 0 To dtObj.Rows.Count - 1
                strSCValue = FrontObject.MakeHTMLString(dtObj.Rows(intSCLoop), strQry, intSCIdx)
                If Trim(strSCValue) <> "" Then intSCIdx += 1
                strSCValue = Replace(strSCValue, "<tr>", "<tr><td width=1%' nowrap>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                strDisplayString &= strSCValue
            Next
            ' ------------------------------------------------------------
            strDisplayString &= "</table>"
            ' =========================================================================================================

            Return strDisplayString
        End Function

        Public Function SaveSelectionCriteriaSetting(ByVal strSCFormID As String, ByVal strSCUserID As String, ByVal strSCContentID As String, ByVal strToSave As String) As Boolean
            Dim int0Save As Integer
            Dim strSvQry, arrRows(), arrVal() As String


            ' --- Split Vales to Save ------------------------------------
            arrRows = strToSave.Split("|")
            If IsNothing(arrRows) Then Return True
            ' ------------------------------------------------------------

            ' == Save Data ============================================================================================
            For int0Save = 0 To arrRows.Length - 1
                arrVal = Split(arrRows(int0Save), "~")
                If arrVal.Length < 6 Then ReDim Preserve arrVal(5)
                If Val(arrVal(0)) > 0 Then

                    ' --- Parse Date Value ---------------------------------------
                    If InStr("__DT__DTP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(2) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(2), CommonFxn.User.UserPreferences.Item("DateFormat"), 1)
                    End If
                    If InStr("__DTP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(3) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(3), CommonFxn.User.UserPreferences.Item("DateFormat"), 1)
                    End If
                    If InStr("__CBOD__CBOP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(4) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(4), CommonFxn.User.UserPreferences.Item("DateFormat"), 1)
                    End If
                    If InStr("__CBOP__", "_" & Trim(arrVal(1)) & "_") > 0 Then
                        arrVal(5) = CommonFxn.DateCheck.ConvertDateFormat(arrVal(5), CommonFxn.User.UserPreferences.Item("DateFormat"), 1)
                    End If
                    ' ------------------------------------------------------------

                    ' --- Check if Record Exists ---------------------------------
                    strSvQry = FrontObject.RetrieveInfo("userFormConfigDetail", "FormID = '" & Trim(strSCFormID) & "' And ContentID = '" & Trim(strSCContentID) & "' " & _
                        "       And ObjID = " & Val(arrVal(0)) & " And UserID  " & IIf(Trim(strSCUserID) = "", "is null", " = '" & Trim(strSCUserID) & "'") & "", "ContentID")
                    If Trim(strSvQry) = "" Then    ' Insert
                        strSvQry = "insert into UserFormConfigDetail ( UserID, FormID, ContentID, ObjID, " & _
                            " DefaultValue, DefaultValue1, DefaultValue2, DefaultValue3, SeqNo, ShowNoShow ) " & _
                            " values( " & IIf(Trim(strSCUserID) = "", "null", "'" & Trim(strSCUserID) & "'") & ", " & _
                            " '" & Trim(strSCFormID) & "', " & _
                            " '" & Trim(strSCContentID) & "', " & Val(arrVal(0)) & ", " & _
                            " '" & Replace(Trim(arrVal(2)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(3)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(4)), "'", "''") & "', " & _
                            " '" & Replace(Trim(arrVal(5)), "'", "''") & "', " & _
                            " " & int0Save & ", 1) "
                        If CommonFxn.ExecuteQuery(strSvQry) < 0 Then Return False
                    Else                                                            ' Update
                        strSvQry = "Update UserFormConfigDetail set " & _
                            " DefaultValue = '" & Replace(Trim(arrVal(2)), "'", "''") & "', " & _
                            " DefaultValue1 = '" & Replace(Trim(arrVal(3)), "'", "''") & "', " & _
                            " DefaultValue2 = '" & Replace(Trim(arrVal(4)), "'", "''") & "', " & _
                            " DefaultValue3 = '" & Replace(Trim(arrVal(5)), "'", "''") & "', " & _
                            " SeqNo = " & int0Save & ", ShowNoShow = 1 " & _
                            " Where FormID = '" & Trim(strSCFormID) & "' And ContentID = '" & Trim(strSCContentID) & "' And ObjID = " & Val(arrVal(0)) & " " & _
                            "       And UserID " & IIf(Trim(strSCUserID) = "", "is null", " = '" & Trim(strSCUserID) & "'") & " "
                        If CommonFxn.ExecuteQuery(strSvQry) < 0 Then Return False
                    End If
                    ' ------------------------------------------------------------
                End If
            Next
            ' =========================================================================================================
            Return True
        End Function
#End Region

#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FORMCONFIGATTENTIONS', FormConfigAttentions, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ---- Form Configuration Attention ------------------------------------
            sbScript.Append(BuildClientSideScript_FormConfigAttentions())
            '' ----------------------------------------------------------------------

            '---------- Post Action ---------------------------------------------
            sbScript.Append("function PostAction() {" & vbNewLine)
            If Trim(sPostActionButton) <> "" Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("       SetParentWindowAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
                Else
                    sbScript.Append("       SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
                End If
            End If

            If IsSystem Then
                sbScript.Append("   alert('Configuration Saved Successfully.');" & vbNewLine)
                sbScript.Append("   return;" & vbNewLine)
            Else
                sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '---------- Page Load -----------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            If Not Page.IsPostBack And intOpenMode = 0 Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '800~600'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Trim(strFormDs)) & "...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(800, 600, true); " & vbNewLine)
                End If
            End If
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append("</script>" & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace

