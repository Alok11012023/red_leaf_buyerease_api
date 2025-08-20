Namespace BuyerEaseBH

    Partial Class FormConfigShuffleDetail
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strOptionID As String

        Public dtFormContent, dtFormConfig As DataTable
        Public strFormID, sC1Win, sPostActionButton, strContentID, strFormDs As String
        Public iCalledFrom As Integer
#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(FormConfigShuffleDetail))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strFormID = Trim(Request("FormID"))
            strContentID = Trim(Request("ContentID"))
            iCalledFrom = Val(Request("CalledFrom"))
            sPostActionButton = Trim(Request("PostActionButton"))

            ' --- Load Form Contents ----------------------------------------------------
            dtFormContent = FrontObject.GetFormConfigObjectDetail(strFormID, strContentID, , True)
            If dtFormContent.Rows.Count < 1 Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            strFormDs = Trim(dtFormContent.Rows(0).Item("ContentDs"))
            '----------------------------------------------------------------------------
            Me.Title = strFormDs
        End Sub
        Protected Sub Page_PreRender(ByVal sender As System.Object, ByVal e As EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("FormConfigShuffleDetail")
            BuildClientSideScript()
        End Sub
#End Region

#Region " Display And Reset "
        Public Sub DisplayContents()
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' align='center' width='100%'>")

            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class='GroupHead' style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;Configure&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & Trim(sC1Win) & Chr(34) & ")' tabindex='94' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Form Data ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderBottomSilver questext2'>")
            Response.Write("<table name='FormConfigShuffleDetail_Table' id='FormConfigShuffleDetail_Table' width='100%' font='Arial' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' class='BorderRightSilver BorderBottomSilver'>")
            Response.Write("<span class='NinePX'><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigShuffleDetail_Shuffle_Top' name='btnFormConfigShuffleDetail_Shuffle_Top' onclick='FormConfigShuffleDetail_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigShuffleDetail_Shuffle_Up' name='btnFormConfigShuffleDetail_Shuffle_Up' onclick='FormConfigShuffleDetail_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigShuffleDetail_Shuffle_Dn' name='btnFormConfigShuffleDetail_Shuffle_Dn' onclick='FormConfigShuffleDetail_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigShuffleDetail_Shuffle_Last' name='btnFormConfigShuffleDetail_Shuffle_Last' onclick='FormConfigShuffleDetail_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnFormConfigShuffleDetail_Shuffle_MoveTo' name='btnFormConfigShuffleDetail_Shuffle_MoveTo' onclick='FormConfigShuffleDetail_ShuffleRow(0)' value='Move To' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Save Option ----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='left' valign='top' class=''>")
            Response.Write("<input type='button' name='btnReset' id='btnReset' value='Load Defaults' class='InputButtonBorder XXSmall' style='width: 120px; height: 20px' onclick='FormConfigShuffleDetail_ResetConfig()' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' name='btnSave' id='btnSave' value='Update' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick='FormConfigShuffleDetail_SaveConfig()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetFormContent(ByVal str0FormID As String, ByVal str0ContID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.ResetFormConfigDetail(str0FormID, str0ContID)
            Return ""
        End Function
#End Region

#Region " Save "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormContent(ByVal str0FormID As String, ByVal str0ContID As String, ByVal strSaveString As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim intSvLoop As Integer
            Dim strQry, arrSaveString(), arrSaveVal() As String
            Dim dsSFC As DataSet

            If Trim(strSaveString) = "" Then Return ""
            arrSaveString = Split(strSaveString, "|")

            If Not CommonFxn.User.LoggedIn Then Return "Session Expired"

            For intSvLoop = 0 To arrSaveString.Length - 1
                arrSaveVal = Split(arrSaveString(intSvLoop), "~")
                If arrSaveVal.Length > 2 Then
                    strQry = "Select ContentID From UserFormConfigDetail " & _
                        " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                        "       And ContentID = '" & Trim(Replace(str0ContID, "'", "''")) & "' " & _
                        "       And ObjID = '" & Val(arrSaveVal(1)) & "' " & _
                        "       And UserID = '" & Trim(CommonFxn.User.ID) & "' "
                    dsSFC = CommonFxn.GetData(strQry)

                    If dsSFC.Tables(0).Rows.Count < 1 Then  ' Insert
                        strQry = "Insert Into UserFormConfigDetail (UserID, FormID, ContentID, ObjID, " & _
                            " SeqNo, DefaultValue, DefaultValue1, DefaultValue2, DefaultValue3, ShowNoShow) " & _
                            " Values ('" & Trim(CommonFxn.User.ID) & "', " & _
                            " '" & Trim(Replace(str0FormID, "'", "''")) & "', " & _
                            " '" & Trim(Replace(str0ContID, "'", "''")) & "', " & _
                            " " & Val(arrSaveVal(1)) & ", " & _
                            " " & intSvLoop & ", '" & Trim(Replace(arrSaveVal(3), "'", "''")) & "', " & _
                            " '" & Trim(Replace(arrSaveVal(4), "'", "''")) & "', " & _
                            " '" & Trim(Replace(arrSaveVal(5), "'", "''")) & "', " & _
                            " '" & Trim(Replace(arrSaveVal(6), "'", "''")) & "', " & _
                            " " & Val(arrSaveVal(2)) & ") "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error"
                    Else                                    ' Update
                        strQry = "Update UserFormConfigDetail Set " & _
                            " ShowNoShow = " & Val(arrSaveVal(2)) & ", " & _
                            " SeqNo = " & intSvLoop & ", " & _
                            " DefaultValue = '" & Trim(Replace(arrSaveVal(3), "'", "''")) & "', " & _
                            " DefaultValue1 = '" & Trim(Replace(arrSaveVal(4), "'", "''")) & "', " & _
                            " DefaultValue2 = '" & Trim(Replace(arrSaveVal(5), "'", "''")) & "', " & _
                            " DefaultValue3 = '" & Trim(Replace(arrSaveVal(6), "'", "''")) & "' " & _
                            " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                            "           And ContentID = '" & Trim(Replace(str0ContID, "'", "''")) & "' " & _
                            "           And ObjID = " & Val(arrSaveVal(1)) & " " & _
                            "           And UserID = '" & Trim(CommonFxn.User.ID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error"
                    End If
                End If
            Next
            Return ""
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_FormConfigShuffleDetail() As String
            Dim intLoopCount As Integer
            Dim strSomeScript, strCaption, strShowNoShow, strDefaultValue, strObjID As String

            If IsNothing(dtFormContent) Then Return ""
            If dtFormContent.Rows.Count < 1 Then Return ""

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("FormConfigShuffleDetailJS", "Scripts/FormConfigShuffleDetail.js")
            strSomeScript &= "FormConfigShuffleDetail_setVars(2, " & CommonFxn.User.ScreenType & ",'" & strFormID & "', '" & strContentID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For intLoopCount = 0 To dtFormContent.Rows.Count - 1
                strCaption = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("objCaption")), "'", "&#39;")
                strShowNoShow = Format(dtFormContent.Rows(intLoopCount).Item("ShowNoShow"), "0")
                strDefaultValue = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("DefaultValue")), "'", "&#39;") _
                    & "~" & Replace(Trim(dtFormContent.Rows(intLoopCount).Item("DefaultValue1")), "'", "&#39;") _
                    & "~" & Replace(Trim(dtFormContent.Rows(intLoopCount).Item("DefaultValue2")), "'", "&#39;") _
                    & "~" & Replace(Trim(dtFormContent.Rows(intLoopCount).Item("DefaultValue3")), "'", "&#39;")
                strObjID = Val(dtFormContent.Rows(intLoopCount).Item("ObjID"))

                strSomeScript &= "FormConfigShuffleDetail_addItem( '" & strCaption & "', '" & strShowNoShow & "', '" & strDefaultValue & "', '" & strObjID & "');" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "FormConfigShuffleDetail_SetIndex(FormConfigShuffleDetail_Heading_Rows);" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FORMCONFIGSHUFFLEDETAIL', FormConfigShuffleDetail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ---- Form Configuration Shuffle Details ------------------------------
            sbScript.Append(BuildClientSideScript_FormConfigShuffleDetail())
            '' ----------------------------------------------------------------------

            '---------- Post Action ---------------------------------------------
            sbScript.Append("function PostAction() {" & vbNewLine)
            If Trim(sC1Win) <> "" And iCalledFrom > 0 Then
                sbScript.Append("       jsC1Window_SetAttribute('" & sC1Win & "','url','' + jRootPath + '/Helps/FormConfigReportSelection.aspx?FormID=" & strFormID & "&ContentID=" & strContentID & "&PostActionButton=" & sPostActionButton & "&__gsC1Win=" & sC1Win & "');" & vbNewLine)
                sbScript.Append("       return;" & vbNewLine)
            ElseIf Trim(sC1Win) <> "" Then
                sbScript.Append("       SetParentWindowAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
            Else
                sbScript.Append("       SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append("function jsContentPageLoad() {" & vbNewLine)
            If Not Page.IsPostBack And iCalledFrom < 1 Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '600~400'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Trim(strFormDs)) & "...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(600, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace

