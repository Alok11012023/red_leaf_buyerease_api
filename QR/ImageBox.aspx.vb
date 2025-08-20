Namespace BuyerEaseBH
    Partial Class ImageBox
        Inherits System.Web.UI.Page
        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public dtDigitals As DataTable
        Public strSection, strSectionID, strPONo, strItemDescr As String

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ImageBox))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            FrontObject = New FrontCommon(CommonFxn)

            strSection = Trim(Request("Section"))
            strSectionID = Trim(Request("SectionID"))
            strPONo = Trim(Request("PONo"))
            strItemDescr = Trim(Request("ItemDescr"))

            If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            Me.Title = "Image Box"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            If Trim(strSectionID) = "" Then Return False
            If Trim(strSection) = "" Then Return False

            strQry = " Select QRHdrID + '~' + ISNULL(QRPOItemHdrID,'') + '~' + ISNULL(img.Title,'') As Val, img.ImageName , " & _
                " ISNULL(img.ImagePathID,'') as PathToken " & _
                " From QRPOItemDtl_Image img " & _
                " Where img.pRowID in (Select Data From dbo.Split(ISNULL((Select Digitals From {0} Where pRowID = '" & strSectionID & "'),''),',') ) " & _
                " Order by img.QRPOItemHdrID, img.ImageSqn, img.pRowID "

            Select Case strSection.ToUpper()
                Case "QRPARAM"
                    strQry = String.Format(strQry, "QRQualiltyParameterFields")
                Case "FITNESSCHECK"
                    strQry = String.Format(strQry, "QRPOItemFitnessCheck")
                Case "ITEMMEASUREMENT"
                    strQry = String.Format(strQry, "QRPOItemDtl_ItemMeasurement")
                Case "WORKMANSHIP"
                    strQry = String.Format(strQry, "QRAuditBatchDetails")
                Case "PACKINGMEASUREMENT"
                    If strSectionID.Contains("_") Then
                        strQry = " Select QRHdrID + '~' + ISNULL(QRPOItemHdrID,'') + '~' + ISNULL(img.Title,'') As Val, img.ImageName , " & _
                            " ISNULL(img.ImagePathID,'') as PathToken " & _
                            " From QRPOItemDtl_Image img " & _
                            " Where 1 = 1 " & _
                            " And img.pRowID in (Select Data From dbo.Split(ISNULL((Select PKG_Me_" & Split(strSectionID, "_")(0) & "_Digitals From QRPOItemHdr Where pRowID = '" & Split(strSectionID, "_")(1) & "'),''),',') ) " & _
                            " Order by img.QRPOItemHdrID, img.ImageSqn, img.pRowID "
                    End If
            End Select

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            dtDigitals = DataSet.Tables(0)
          
            Return True
        End Function
#End Region

#Region " Build Client Side Script "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 --------------------------------------
            sbScript.Append("<script type='text/jscript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/jscript' language='javascript' src='../../ajax/BuyerEaseBH.ImageBox,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ---- Include Script Files ---------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' -----------------------------------------------------------------

            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('IMAGEBOX', ImageBox, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
           

            ' ----- Digitals -------------------------------------------------------
            If Not dtDigitals Is Nothing Then
                Dim sVal As String = ""
                For i = 0 To dtDigitals.Rows.Count - 1
                    sVal &= IIf(Trim(sVal) <> "", "|!", "") & i & "~" & FrontObject.FixJSText(Trim(dtDigitals.Rows(i).Item("Val"))) & "~"
                    sVal &= Replace(CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, Trim(dtDigitals.Rows(i).Item("PathToken"))) & "QRImages\" & _
                        Trim(dtDigitals.Rows(i).Item("ImageName")), "\", "\\") & "~" & Trim(dtDigitals.Rows(i).Item("PathToken")) & "~" & Trim(dtDigitals.Rows(i).Item("ImageName"))

                Next
                sbScript.Append("var ImageBox_SelectedImgIndex = -1;" & vbNewLine)
                sbScript.Append("var ImageBox_PONo = '" & strPONo & "';" & vbNewLine)
                sbScript.Append("var ImageBox_ItemDescr = '" & FrontObject.FixJSText(strItemDescr) & "';" & vbNewLine)
                sbScript.Append("var ImageBox_ImgArray = '" & sVal & "'" & vbNewLine)
                sbScript.Append("ImageBox_ImgArray = ImageBox_ImgArray.split('|!');" & vbNewLine)
            End If
            ' ----------------------------------------------------------------------'

            sbScript.Append("function pLoad(){" & vbNewLine)
            sbScript.Append("   showImage(1);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace