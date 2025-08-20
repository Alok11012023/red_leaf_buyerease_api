Namespace BuyerEaseBH

    Partial Class UDPEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon



        Protected WithEvents btnRemove As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnEnable As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnDisable As System.Web.UI.HtmlControls.HtmlInputButton

        Public Dataset As New DataSet
        Dim dsTemp As New DataSet
        Public dtDtl As New DataTable

        Public strOptionID, strCommunityID, strContextID, strContextString, strContextType As String
        Public intDtFormat, intPageSize, intParentID, intMode As Integer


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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Dim strParam, arrParam() As String
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strCommunityID = Trim(Request("CommunityID"))
            strContextID = Trim(Request("ContextID"))
            strContextType = Request("ContextType")
            strContextString = Trim(Request("ContextString"))
            intParentID = Val(Request("ParentID"))
            strParam = Trim(Request("Param"))
            arrParam = Split(strParam, "|")
            intMode = Val(Request("Mode"))
            If arrParam.Length < 2 Then ReDim Preserve arrParam(2)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If strContextID = "" Then Response.Redirect(CommonFxn.GErrorPage)

            'If Not Page.IsPostBack Then txtSearch.Value = Trim(arrParam(1))
            FillData()
            Me.Title = " UDP(s)" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillData()
            Dim strSql As String

            strSql = "Select ISNULL(U.pRowID,'') as pRowID, ISNULL(GM.pGenRowID,'') as pGenRowID, " & _
                " ISNULL(GM.MainID,'') as UDPType,  ISNULL(GM.MainDescr,'') as Type, " & _
                " ISNULL(GM.SubDescr,'') as UDPDescr,  ISNULL(U.UDPValue,'') as UDPValue, " & _
                " ISNULL(U.UDPID,'') as UDPID, 0 as recDirty " & _
                " From GenMst GM " & _
                " Inner Join UDPs U On U.UDPID = GM.pGenRowID And U.ContextType = GM.MainID " & _
                " Where GM.GenID='310' And GM.recEnable = 1 And GM.MainID = '" & strContextType & "' " & _
                " and U.ContextID = '" & strContextID & "' and ContextType = '" & strContextType & "' " & _
                "              UNION " & _
                " Select '' as pRowID,  ISNULL(GM.pGenRowID,'') as pGenRowID, " & _
                " ISNULL(GM.MainID,'') as UDPType,  ISNULL(GM.MainDescr,'') as Type, " & _
                " ISNULL(GM.SubDescr,'') as UDPDescr,  '' as UDPValue, " & _
                " '' as UDPID, 0 as recDirty " & _
                " from GenMst GM " & _
                " Where GM.GenID='310' And GM.recEnable = 1 And GM.MainID = '" & strContextType & "'  " & _
                "    and pGenRowID Not In (Select UD.UDPID from UDPs UD " & _
                " Where UD.UDPID = GM.pGenRowID and UD.ContextID = '" & strContextID & "' ) " & _
                " Order By pGenRowID"
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

        End Sub
#End Region

        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry, strNewRowID As String
            If Not GetUDPDetails() Then Exit Sub

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If

            ' -- Save UDPs Details ------------------------------------
            For i = 0 To dtDtl.Rows.Count - 1
                If Trim(dtDtl.Rows(i).Item("recDirty")) < 1 Then Continue For
                If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                    If Trim(dtDtl.Rows(i).Item("UDPValue")) <> "" Then
                        strNewRowID = CommonFxn.GenerateNewID("UDPs")
                        strQry = " Insert into UDPs (pRowID, LocID, UDPID, ContextID, " & _
                            " ContextType, UDPValue, recEnable, recDirty, recUser) " & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & dtDtl.Rows(i).Item("pGenRowID") & "', '" & strContextID & "', " & _
                            " '" & strContextType & "', '" & Replace(Trim(dtDtl.Rows(i).Item("UDPValue")), "'", "''") & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "UDPs") < 0 Then
                            ErrorCode2Msg("Could not Insert UDP Data")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Exit Sub
                        End If
                    End If
                Else
                    If Trim(dtDtl.Rows(i).Item("UDPValue")) <> "" Then
                        strQry = " Update UDPs set " & _
                            " UDPValue = '" & Replace(Trim(dtDtl.Rows(i).Item("UDPValue")), "'", "''") & "' " & _
                            " Where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Updation", "UDP") < 0 Then
                            ErrorCode2Msg("Could not Update UDP")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Exit Sub
                        End If
                    Else
                        If Trim(dtDtl.Rows(i).Item("prowid")) <> "" Then
                            strQry = "delete from  UDPs where prowid='" & dtDtl.Rows(i).Item("pRowid") & "'"
                            If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Updation", "UDP") < 0 Then
                                ErrorCode2Msg("Could not Update UDP")
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                Exit Sub
                            End If
                        End If
                    End If
                End If
            Next
            ' --------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            FillData()
        End Sub
        Private Function GetUDPDetails() As Boolean
            Dim intLoop As Integer
            Dim dr(), dr1 As DataRow

            Dim blnIsAnyDirty As Boolean

            Dim strUDPValue(), strUDPID(), strUPDpRowID() As String

            ' -- Get Form Values -------------------------------
            strUDPValue = Request.Form.GetValues("txtUDP")
            strUDPID = Request.Form.GetValues("hdUDPID")
            strUPDpRowID = Request.Form.GetValues("hdpRowID")

            If IsNothing(strUDPID) Then Return True
            If strUDPID.Length > dtDtl.Rows.Count Then ReDim Preserve strUDPID(dtDtl.Rows.Count - 1)
            If IsNothing(strUDPValue) OrElse strUDPValue.Length < strUDPID.Length Then ReDim Preserve strUDPValue(strUDPID.Length - 1)
            If IsNothing(strUPDpRowID) OrElse strUPDpRowID.Length < strUDPID.Length Then ReDim Preserve strUPDpRowID(strUDPID.Length - 1)

            ' -- Set Values to DataTable ------------
            For intLoop = 0 To strUDPID.Length - 1

                dr = dtDtl.Select(" pGenRowID='" & Trim(strUDPID(intLoop)) & "' ")

                If dr.Length > 0 Then
                    dr(0).Item("UDPValue") = Trim(strUDPValue(intLoop))
                    dr(0).Item("pGenRowID") = Trim(strUDPID(intLoop))
                    dr(0).Item("pRowID") = Trim(strUPDpRowID(intLoop))
                    dr(0).Item("RecDirty") = 1
                    dtDtl.AcceptChanges()
                    blnIsAnyDirty = True
                End If

            Next

            Return blnIsAnyDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetOneValuesToOneField(ByVal dr As DataRow, ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dr.Item(strFieldName)) And strObjVal = "Null" Then
                    dr.Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dr.Item(strFieldName)) And strObjVal <> "Null" Then
                    dr.Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dr.Item(strFieldName)) And strObjVal <> "Null" Then
                    If dr.Item(strFieldName) <> strObjVal Then
                        dr.Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dr.Item(strFieldName) <> strObjectValue Then
                    dr.Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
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
            sbScript.Append(" InitJS('UDPENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
