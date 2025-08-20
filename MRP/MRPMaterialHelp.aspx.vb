Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class MRPMaterialHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Dim objParam As HelpParameters
        Public HelpSet As DataSet
        Public HelpTable As New DataTable
        Public MyParam, HelpIds As New Collection
        Public HelpCaption As New Dictionary(Of String, Object)
        Public HelpNo, strOptionID, ShowSearch, ReturnText, HelpIdField, HelpTextfield, HelpButtonOnSelction, HelpAddONReturnValue, strFabID, strFabType, _
                MyparamSelectiontype, strHelpString, strpRowID, strMoreCriteria, strSelectedIDs, strSelectedDsc As String
        Public ItemFound, intFabType, minWidth, intTotalPages, intSelectedPage, intPageSize, FieldIndex, intHelpType As Integer
        Public ShowCheckbox As Boolean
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
            Ajax.Utility.RegisterTypeForAjax(GetType(MRPMaterialHelp))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Dim dr As DataRow, HelpArr() As String, i As Integer

            objParam = Session("ParameterObject")
            ShowCheckbox = Val(Request("ShowCheckBox")) > 0
            strpRowID = IIf(Request("pRowID") Is Nothing, "", Trim(Request("pRowID")))
            HelpNo = Val(Request("HelpNo"))
            ReturnText = Request("TextAlso")
            strSelectedIDs = Request("SelectedIDs")
            strSelectedDsc = Request("SelectedDsc")
            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            '-------------For Check Box--------------
            intHelpType = Val(Request("HelpType"))
            strMoreCriteria = Trim(Replace(Request("MoreCriteria"), "'", ""))
            '------------------------------------------

            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            HelpButtonOnSelction = Trim(Request("ButtonOnSelction"))
            HelpAddONReturnValue = Trim(Request("AddONReturnValue"))

            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            strFabID = IIf(Request("HelpFabID") <> "", Trim(Request("HelpFabID")), "")
            intFabType = IIf(Val(Request("HelpFabType")) <> 0, Val(Request("HelpFabType")), 0)
            strOptionID = Request("OptionID")
            ItemFound = 0
            InitCollection()
           
            '    objParam.getParameter("Help1")

           
                Dim ArrHelpId(), ArrHelpDsc() As String
            ArrHelpId = strSelectedIDs.Split("~")
            ArrHelpDsc = strSelectedDsc.Split("~")
                If ArrHelpDsc.Length > 0 And ArrHelpId.Length > 0 Then
                HelpTable.Columns.Add("Material")
                    HelpTable.Columns.Add("ReturnValues")
                    For i = 1 To ArrHelpDsc.Length - 1
                        dr = HelpTable.NewRow()
                    dr.Item("Material") = ArrHelpDsc(i)
                        dr.Item("ReturnValues") = ArrHelpId(i)
                        HelpTable.Rows.Add(dr)
                    Next
                End If
                'HelpTable = HelpSet.Tables(0)
           
            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(HelpTable.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

            If Not Page.IsPostBack Then   'Or Request("txtSearch") <> ""
                BtnSearchGo_ServerClick(sender, e)
            End If

            Me.Title = "Select Input Material"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub BtnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub

        Private Sub InitCollection()
            Dim ds As DataSet, dt As DataTable, intLoop As Integer
            Dim PrmSelectionType As String, PrmCaption As String, PrmQuery As String
            Dim PrmShowColumn As String, PrmLinkon As String, PrmSearchOn, sVal As String
            Dim srchflds() As String

            'ds = CommonFxn.GetData("Select * from helpsubsystem where HelpId=" & HelpNo)
            'dt = ds.Tables(0)

            MyparamSelectiontype = "1"
            PrmCaption = "Selecte Activity"
            PrmQuery = ""
            PrmShowColumn = "Activity"
            PrmLinkon = "Activity"
            PrmSearchOn = ""
           

            ShowSearch = ""
            strHelpString = ""
            BuildCaptionConfig()

            'Dim xcol As New Collection
            '    xcol.Add(Trim(dt.Rows(intLoop).Item("SelectionType")), "SelectionType")
            '    sVal = SetCaption(Trim(dt.Rows(intLoop).Item("Caption")))
            'xcol.Add(Trim(sVal), "Caption")
            'xcol.Add(Trim("", "Query")
            'xcol.Add(Trim("Activity", "ShowColumn")
            'xcol.Add(Trim(dt.Rows(intLoop).Item("Linkon")), "Linkon")
            'xcol.Add(Trim(dt.Rows(intLoop).Item("SearchOn")), "SearchOn")
            'HelpIds.Add(xcol, dt.Rows(intLoop).Item("HelpId"))
               
        End Sub

       
        Private Sub BuildCaptionConfig()
            If Trim(strHelpString) = "" Then Exit Sub
            Dim sVal, arr(), arrVal() As String
            Dim iLoop As Integer
            arr = Split(strHelpString, ")HC(")
            If Trim(arr(0)) = "" Then Exit Sub

            For iLoop = 0 To arr.Length - 1
                If Trim(arr(iLoop)) = "" Then Continue For
                arrVal = Split(arr(iLoop), "|")
                If arrVal.Length < 2 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(1)) = "" Then Continue For
                sVal = Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption(Trim(arrVal(1))), "'", "&#39;")
                If Trim(sVal) = "" Then sVal = Trim(arrVal(0))
                HelpCaption.Add(Trim(arrVal(0)), sVal)
            Next
        End Sub

        Public Function SetCaption(ByVal sVal As String) As String
            If IsNothing(HelpCaption) OrElse HelpCaption.Count < 1 OrElse Trim(sVal) = "" Then Return Trim(sVal)
            For Each item As KeyValuePair(Of String, Object) In HelpCaption
                sVal = Replace(sVal, item.Key, item.Value)
            Next
            Return sVal
        End Function

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.MRPMaterialHelp,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('HELPFORM', MRPMaterialHelp, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            'If HelpTable.Rows.Count = 1 Then
            '    sbScript.Append(" selectme('" & Replace(Replace(Replace(Replace(HelpTable.Rows(0).Item(MyParam.Item("Linkon")), " ", "_"), "'", "\'"), Chr(9), ""), Chr(13), "") & "','" & Replace(Replace(HelpTable.Rows(0).Item("ReturnValues"), " ", "_"), "'", "\'") & "');")
            'End If

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(600, 400, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
