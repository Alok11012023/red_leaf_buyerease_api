Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class TermsOfService
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public sMID, sProductName, sSupplierName, sSupplierCode As String

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sMID = Trim(Request("MID"))
            sSupplierName = "<a target='_blank' href=" & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & " " _
                    & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>"

            sSupplierCode = "<a target='_blank' href=" & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & " " _
                    & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("SupplierCode")) & "</a>"

            sProductName = "<a target='_blank' href=" & Chr(34) & Trim(CommonFxn.SystemValues.Item("ProductURL")) & Chr(34) & " " _
                    & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "</a>"

            InitializeTOSDictionary()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
            tblTOS_TOC.Visible = String.IsNullOrEmpty(sMID)
            tblTOS_Content.Visible = Not String.IsNullOrEmpty(sMID)
            If String.IsNullOrEmpty(sMID) Then
                DisplayTOSDictionary()
            Else
                DisplayTOSContent()
            End If
        End Sub

        Private Sub DisplayTOSContent()
            Dim aTOS As ArrayList = DirectCast(Nothing, ArrayList)
            Try
                aTOS = dTOS(sMID)
            Catch
            End Try

            If aTOS Is Nothing OrElse aTOS.Count < 3 Then
                Return
            End If

            Dim sVal As String = ""

            Select Case sMID
                '#Region " I. Title, Proprietary Rights, & Trade Secrets "
                Case "P01"
                    sVal = "<span class='NormalJutify'>" & "" & sProductName & " title, application, software, and its services are trade secrets of " & sSupplierName & ", " & " embodying substantial creative efforts, copyright-able material and confidential ideas, information, and expression." & "</span><br /><br class='NinePX' />" & "<li class='BODY'>" & sSupplierName & " shall provide only the executables to the customer. The copyright, source-code plus the related system documentation would remain " & sSupplierName & "’s property.</li>" & "<br class='FourPX' />" & "<li class='BODY'>The customer shall not carry out any reverse engineering of " & sProductName & " or attempt to hack into its code or otherwise use this application for development of any product/application similar in intent to " & sProductName & ".</li>" & "<br class='FourPX' />" & "<li class='BODY'>The customer shall not print, copy, reproduce, distribute, and modify the documents, software, database, technical know-how, or the information shared from time to time in whole or part thereof.</li>"
                    Exit Select
                    '#End Region

                    '#Region " II. Support Boundaries "
                Case "P02"
                    sVal = "<span class='BODY'>" & "Use of " & sSupplierName & " services requires a certain level of knowledge in the use of Internet languages, protocols, software, industry, and domain. This level of knowledge varies depending on the anticipated use and expectations out of the services subscribed." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "The Data Administration would remain the customer’s sole responsibility and " & sSupplierName & " shall bear no responsibility for any damage that occurs due to power failure, accident, fire, or any other unforeseen event. " & "</span><br /><br class='NinePX' /><span class='BODY'>" & "It remains the customer’s responsibility to verify and use the software in all the cases.  They are required to feed the necessary information within the stipulated time so as to enable the smooth implementation." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "The customer is responsible for feeding the information, entering the data, uploading the contents, and providing restricted access to its respective users.  Implementation and configuration services are limited to installing the software (on customer’s site or on " & sProductName & " server as specified in the contract agreement) and to provide adequate training of know-how’s to use the software. " & "</span><br /><br class='NinePX' /><span class='BODY'>" & "However, our team of domain experts will be happy to prepare a quote to fit your specific requirements. " & sSupplierName & " provides technical support for services only to its subscribers and limits the technical support to its area of expertise. " & "</span><br /><br class='NinePX' /><span class='BODY'>" & "" & sSupplierName & " provides support related to " & sProductName & " features to maximize the benefits out of its services. " & sSupplierName & " does not provide technical support to the customers’ end-customers. " & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " III. Data Integrity "
                Case "P03"
                    sVal = "<span class='BODY'>" & "The customer / subscriber is responsible for keeping a complete and current copy of their application, data, and files as a backup on a remote system (not solely on " & sSupplierName & "’s servers)." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "" & sSupplierName & " is NOT RESPONSIBLE for any lost files, information, or data." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "" & sSupplierName & " makes regular internal backups of internal system configurations and databases. These backups are NOT intended for keeping backups of subscriber’s application, database, or files†." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "Although " & sSupplierName & " backups may include subscriber sites, data, and information for disaster recovery purposes, these backups are not to be relied on by the subscriber. " & sSupplierName & " does not guarantee to possess the most current copy of a subscriber's data in its own backups." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " IV. Acceptance & Acknowledgement Norms "
                Case "P04"
                    sVal = "<span class='BODY'>" & "Final responsibility is with the customer to ensure and confirm that the software is working properly, tested for any deficiencies or errors, and is working as originally intended." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "If the customer does not respond with any feedback and corrections within five business days (unless pre-agreed) upon the final stage of the moving process, it will be assumed that the work is accepted and the completion of the software moving process to next stage is approved." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " V. Service Uptime & Continuity "
                Case "P05"
                    sVal = "<span class='BODY'>" & "The necessary precautions have been taken in testing the software and to provide the infrastructure to keep the software services continuously up & running†.  Customer / subscriber acknowledge that the service provided is of such a nature that the service can be interrupted for many reasons other than the negligence of " & sSupplierName & "" & "</span><br /><br class='NinePX' /><span class='BODY'>" & "The service continuity guarantee does not cover any areas where " & sSupplierName & " has no direct influence, such as web-server issues, backbone provider failures, fibre-optic main line cuts, DNS or Registrar issues, routing issues between subscriber location and data center where web server is located, etc." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "The uptime guarantee is also not applicable if the service interruption was caused by external issues such as Acts of God, Wars or any other natural or unnatural events that " & sSupplierName & " cannot directly influence." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " VI. Customization Services "
                Case "P06"

                    sVal = "<span class='NormalJutify'>" & "Based on the industry standards, " & sProductName & " is built on the best practices and business processes, but unlikely if you still feel that customization is required then it is recommended to initiate any customization request only once the software is used by the end-users for a reasonable amount of time." & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>A. Planning and Ordering Process</span><br class='NinePX' />" & "<span class='BODY'>" & "The customer / subscriber should prepare a list of requirements describing the Gaps in the application.  These specifications should be given to " & sProductName & " technical team for a ball-park (rough) estimate.  Principally agreeing on the estimates, a letter of intent needs to be released with a nominal token fee of 20% of the ball-park estimates." & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>B. Scope Revision Process</span><br class='NinePX' />" & "<span class='BODY'>" & "Having engaged " & sProductName & " technical team and domain analysts, the specification shall be validated with respect to its technical feasibility and for a realistic estimate.  A project charter shall mutually be draft stating the deliveries." & "</span><br /><br class='FourPX' />" & "<span class='BODY'>" & "The process shall further advance with a contract agreement and a total payment of 60% of the final (revised) estimation." & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>C. Approval Process</span><br class='NinePX' />" & "<span class='BODY'>" & "During the project development process, " & sSupplierName & " may provide regular design and project updates based on the project charter. While " & sSupplierName & " performs its own testing of the entire application and functionality, the final responsibility lies with the customer to ensure that the modules and the complete project has been tested for any deficiencies or errors and to confirm that the site is operating as originally intended." & "</span><br /><br class='FourPX' />" & "<span class='BODY'>" & "It is expected that the customer responds with any feedback and corrections within the timelines specified with every update, to ensure that the project can be completed on time. If the customer does not respond within five business days (unless pre-agreed) upon delivery of the software / update, it will be assumed that the work is accepted and the completion of the project approved. Any further changes must be requested in the form of maintenance or as a separate sub-contract as applicable." & "</span><br /><br class='FourPX' />" & "<span class='BODY'>" & "Customer is required to release the balance payment of 40% of the project value along with the delivery and approval process." & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>D. Warranty & Sign-off Policy</span><br class='NinePX' />" & "<span class='BODY'>" & "The final delivery shall follow a one month warranty period (if not specified otherwise) to handle the teething issues that may have left in the software during the project design or coding process." & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>E. Ownership and Copyright</span><br class='NinePX' />" & "<span class='BODY'>" & "Since " & sProductName & " Cost model is based on amortizing cost of development, enhancement, and maintenance across its customers, all these customization shall be a part of the base " & sProductName & " product and shall be propriety of " & sSupplierName & "" & "</span><br /><br class='NinePX' />" & "<span class='NormalJutify Bold'>F. Non-disclosure of Confidential Information</span><br class='NinePX' />" & "<span class='BODY'>" & "" & sSupplierName & " agrees not to use any confidential Information disclosed to it by the customer for its own use or for any purpose other than to carry out discussions concerning, and the undertaking of, the moving process." & "</span><br /><br class='FourPX' />" & "<span class='BODY'>" & "Confidential Information includes, but not limited to, login information, passwords, files, databases (including, but not limited to, products, services, and customers), web designs, configuration information, or financial information of the customer." & "</span><br /><br class='NinePX' />"
                    Exit Select
                    '#End Region

                    '#Region " VII. Payment "
                Case "P07"
                    sVal = "<span class='BODY'>" & "Establishment of " & sProductName & " and its services are dependent upon receipt of payment of stated charges by " & sSupplierName & " Subsequent payments are due on the anniversary date of the month for that year’s service or whichever is the selected billing cycle." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "All payments shall be made in the name of " & sSupplierName & "" & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " VIII. Order Cancellation "
                Case "P08"
                    sVal = "<span class='BODY'>" & "A customer / subscriber may cancel his/her account and discontinue using " & sSupplierCode & "’s services at any time by intimating to " & sSupplierName & " in writing.  If requesting a cancellation, the customer is requested to briefly explain the reasons for doing so, as well as any suggestions on how " & sSupplierName & " could improve its services. The cancellation will take effect immediately, whereas the subscriber’s account will remain active until the end of the subscription or as desired by the customer / subscriber." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "Account resumption is possible, in case you should re-decide.  However, the resumption of services may warrant re-stating the account, the charges for which shall be at the sole discretion of " & sSupplierName & "" & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " IX. Refund Policy "
                Case "P09"
                    sVal = "<span class='BODY'>" & "Refunds may only be given for an order, if the order is cancelled within 5 days after making the payment and before any work has been done, up to an extent to 75% of the payment or any special term that might be specified in the proposal and/or contract." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "If the work has already begun in terms of installation & configuration process of " & sProductName & " application, the maximum refund will be 50% of the payment. There will be no refund if the software has been configured for the customer / subscriber. If and how much of a refund will be issued depends on the amount of work already completed and is at the sole discretion of " & sSupplierName & "" & "</span><br /><br class='NinePX' /><span class='BODY'>" & "In case of a Letter of Intent (LOI), the work commences with a token amount, followed by a trial usage by a pilot user group.  However and in case, you wish to abort the project at this stage, the token money paid shall be adjusted towards the expenses incurred to configure the software and providing assistance for the trial usage and shall not be refunded or if so agreed in the proposal and/or LOI." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " X. Failure to Pay "
                Case "P10"
                    sVal = "<span class='BODY'>" & "" & sSupplierName & " may temporarily deny, terminate service, or usage of the application upon the failure of the customer / subscriber to pay the charges when due. Such termination or denial will not relieve the subscriber of responsibility for the payment of all accrued charges and any collection fees for the period when the services were discontinued." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " XI. System and Network Security "
                Case "P11"
                    sVal = "<span class='BODY'>" & "The customers, subscribers, or any network users are prohibited from violating or attempting to violate the security of " & sSupplierName & "’s network or any and all components there in. Violations of system or network security may result in civil or criminal liability. " & sSupplierName & " will investigate occurrences which may involve such violations and may involve and cooperate with law enforcement authorities in prosecuting subscribers who are involved in such violations." & "</span>"

                    Exit Select
                    '#End Region

                    '#Region " XII. Suspension of Service or Cancellation "
                Case "P12"
                    sVal = "<span class='BODY'>" & "" & sSupplierName & " reserves the right to suspend the access & use  of its application to any customer / subscriber, if in the judgment of " & sSupplierName & ", the subscriber‘s account is the source or target of a violation of any of the terms of the TOS, or for any other reason which " & sSupplierName & " deems necessary." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "If inappropriate activity is detected, all accounts of the subscriber in question will be deactivated until our investigation is complete. Prior notification to the subscriber is not assured. In extreme cases, law enforcement will be contacted regarding the activity. The subscriber may not be credited for the time the subscriber’s machines were suspended if the subscriber is found to be at fault." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "This license is effective until terminated or cancelled by either side.  On termination of services, the customer is required to return all material supplied by " & sSupplierCode & ", either directly or through anybody else." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XIII. Prohibition of Adult Content "
                Case "P13"
                    sVal = "<span class='BODY'>" & "Subscribers of " & sSupplierName & "’s services are prohibited from storing or posting adult content, or links to adult content, through the subscribed service. All material of pornographic nature is considered adult content. Online image galleries whose primary purpose is the public display of fine art or artistic mediums are not considered to be adult content." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XIV. SPAM and Unsolicited Commercial Email (UCE) "
                Case "P14"
                    sVal = "<span class='BODY'>" & "" & sSupplierName & " takes a zero tolerance approach to the sending of Unsolicited Commercial Email (UCE) or SPAM through our network and services. Customers of " & sSupplierName & " may not use, or permit others to use, our network to partake in UCE distribution. Customers of " & sSupplierName & " may not host or permit hosting of sites or information that is advertised by UCE from other networks." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "Upon notification of an alleged violation of our SPAM policy, " & sSupplierName & " will initiate an immediate investigation. During the investigation, " & sSupplierName & " may restrict customer access to the network to prevent further violations. Subscriber will thereafter be advised of the situation. If a subscriber is found to be in violation of this TOS, " & sSupplierName & " may, at its sole discretion, unilaterally restrict, suspend or terminate the violating customer's account. Further, " & sSupplierName & " reserves the right to pursue civil remedies for any costs associated with the investigation of a substantiated policy violation. " & sSupplierName & " will notify law enforcement officials if the violation is believed to be a criminal offense." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XV. "Fair-Use" Resource Assignment "
                Case "P15"
                    sVal = "<span class='BODY'>" & "" & sSupplierName & " offers high-limit amounts of disk space and other resources, such as bandwidth transfer, database size, filing space, etc. The intention of " & sSupplierName & " is to provide ample resources for customer convenience, so that customers needn't to worry about exceeding limits." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "It is acknowledged by users of " & sSupplierName & " services that these resource allotments are optimized and dedicated towards serving " & sProductName & " usage and self-need information and is not to be used as offsite storage area for electronic files, or as a provisioning service for third party services. All downloadable files or files stored on the server must be available for download via a HTML document stored on the Internet in a publicly or privately accessible area, and must be directly related to the general nature of the software index. Illegal content such as pirated software, music or other media are strictly prohibited and are not allowed on " & sSupplierName & " servers." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "It is also acknowledged by users of " & sSupplierName & " services that these resources are limited by physical restraints of technology as well as by reasonable limits of a shared resource environment. Users must realize that server technology limits the amount of available resources for use, including but not limited to disk drive space, CPU processing power, memory and access speed. " & sSupplierName & " takes measures to utilize the latest and most economically feasible mass server market technology available to provide services. It is furthermore acknowledged by users of " & sSupplierName & " services that all provided services are of a shared-server nature, and other users are sharing the provided space. Customer accounts are placed on a server with up to hundreds of other users. " & sSupplierName & " use this business model in order to offer Software as a Service (SaaS) at inexpensive and affordable rates." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "It is further acknowledged that any single account is entitled to utilize the server resources, within reason, up to what is allotted or by what is physically available. If resources become scarce, " & sSupplierName & " reserves the right to limit resources to a lower limit to preserve the effectiveness of the service for all users. If a particular user is in extreme excess of what the average users of the machine have in use (actually used) of their resource allotments, that customer may be asked to remove content, cut resource usage, or relocate to a dedicated server. This policy only applies to subscribers / communities that are considered to be abusive in service, disk space or resource consumption and where it is evident that the " & Chr(34) & "fair-use" & Chr(34) & " of resources among customers has been breached, particularly in regards to disk space, bandwidth or CPU processing power utilization. Additionally, the communities / subscribers that are found to contain a large number of unlinked files are subject to warning, suspension, or cancellation at the sole discretion of " & sSupplierName & "." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "If a " & Chr(34) & "Fair-Use" & Chr(34) & " breach occurs, which's determination is solely up to " & sSupplierName & ", subscriber may have to remove files from or reduce access to subscriber's account to an extent as determined by " & sSupplierName & ", in order to restore full serviceability to other subscribers affected by the breach. In any case, the subscriber will be notified of any actions that " & sSupplierName & " may have to take." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XVI. Limited Liability "
                Case "P16"
                    sVal = "<span class='BODY'>" & "" & sSupplierName & " is not liable for any damages or data loss that arise from the use of this service. " & sSupplierName & " is not liable for any damages that occur from misinformation or misrepresentation by the customer which may result in a loss or corruption of data." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "Neither " & sSupplierCode & " nor anyone else who has been involved in the design, development, production, or distribution of " & sSupplierCode & "’s software shall be liable for any direct, indirect incidental or consequential damage such as but not limited to, loss of data, loss due to business interruption, loss of business, loss of anticipated profits, loss of opportunities, or any other special or incidental loss, any claim attributable to errors, omissions, or other inaccuracies in the software, or any claim by any third party, relating to direct or indirect business of client or benefits resulting from the use of or inability to use the software.  This limitation will apply even if " & sSupplierName & " has been advised of, or is aware of the possibility of such damage." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "Under no circumstances shall the customer hold " & sSupplierName & " responsible for any loss of data or inability to properly configure business logics or workflows. All customers should have dedicated recent data backups in the event data loss or corruption occurs." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "The maximum liability of " & sSupplierName & " is limited to the amount paid for by the customer for such licenses or services and shall not exceed that amount." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XVII. Damage Control "
                Case "P17"
                    sVal = "<span class='BODY'>" & "Client shall defend, indemnify and hold harmless " & sSupplierName & " from and against all liabilities, judgments, claims, damages, settlements, expenses and costs (including reasonable attorney’s fees, litigation expenses) arising out of or relating to any breach of these of service by client. Client and " & sSupplierName & " will promptly notify each other upon receipt of any third party claim or legal action arising out of or relating to these terms of service." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XVIII. Applicable Law & Jurisdiction "
                Case "P18"
                    sVal = "<span class='BODY'>" & "This Terms of Services (TOS) is subject to the governing laws of New Delhi, India. Courts of competent jurisdiction in New Delhi, India shall hear and decide any disputes." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XIX. Disclosure to Law Enforcement "
                Case "P19"
                    sVal = "<span class='BODY'>" & "The TOS specifically prohibits the use of " & sSupplierName & "’s service for illegal activities. Therefore, customer / subscriber agrees that " & sSupplierName & " may disclose any and all subscriber information to any law enforcement agency that requests such information, provided they posses the proper court-approved warrant, without consent or notification to the customer / subscriber." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XX. Severability "
                Case "P20"
                    sVal = "<span class='BODY'>" & "If any provision of this TOS shall be held to be invalid or unenforceable for any reason, the remaining provisions shall continue to be valid and enforceable. If a court finds that any provision of this TOS is invalid or unenforceable, but that by limiting such provision it would become valid and enforceable, then such provision shall be deemed to be written, construed, and enforced as so limited." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XXI. Indemnification "
                Case "P21"
                    sVal = "<span class='BODY'>" & "Each party (the " & Chr(34) & "Indemnifying Party" & Chr(34) & ") hereby indemnifies the other party (the " & Chr(34) & "Indemnified Party" & Chr(34) & "), its officers, directors, employees and agents, and agrees to defend and hold them harmless from and against any and all liability, damage, loss or expense (including reasonable attorneys fees) arising from any claim, demand, action or proceeding based upon the alleged breach or untruthfulness of any of the Indemnifying Party’s representations or warranties, or incurred in the settlement or avoidance of any such claim, provided, however, that the Indemnified Party shall give prompt notice to the Indemnifying Party of the assertion of any such claims and provided further that Indemnifying Party shall have the right to select counsel and control the defense thereof, subject to right of the Indemnified Party to participate therein." & "</span>"
                    Exit Select
                    '#End Region

                    '#Region " XXII. Miscellaneous Provisions "
                Case "P22"
                    sVal = "<span class='BODY'>" & "Subscriber must provide " & sSupplierName & " real and current contact information at all times. E-mail address, telephone and fax contacts, and mailing address are used, and in that order of preference." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "" & sSupplierName & " takes no responsibility for any material placed on its network by others. " & sSupplierName & " is not responsible for the content of any other websites linked to. Links to other sites are provided as Internet navigation tools only. " & sSupplierName & " disclaims any responsibility for any inappropriate use and any liability to any person or party for any other person or party's violation of this policy." & "</span><br /><br class='NinePX' /><span class='BODY'>" & "" & sSupplierName & " reserves the right to, but is not obligated to, review the content posted via the service and to refuse or remove any such materials in its sole discretion, without notice at any time." & "</span>"
                    Exit Select
                    '#End Region
            End Select

            tdContentNo.InnerHtml = Convert.ToString(aTOS(0)) & ". "
            tdContentSubject.InnerHtml = Convert.ToString(aTOS(1))
            tdContentBody.InnerHtml = sVal

        End Sub

        Private Sub DisplayTOSDictionary()

            Dim tbl As HtmlTable = tblTOS
            Dim tr As HtmlTableRow
            Dim td As HtmlTableCell
            Dim sVal As String, sClass As String, sStyle As String, sAttribute As String
            
            For Each kvp As KeyValuePair(Of String, ArrayList) In dTOS
                If kvp.Value.Count < 3 Then
                    Continue For
                End If

                ' ---- Initialize Valiables --------------------------------------------
                sStyle = ""
                sAttribute = ""
                sClass = "AncHomePage"
                sVal = (FrontObject.ResolveUrl("TermsOfService.aspx") & "?MID=") + kvp.Key

                sVal = "javascript:jsC1Window_Show('" & sVal & "', " & "'TOS - " & Trim(kvp.Value(0)) & ". " & Trim(kvp.Value(1)) & "', " & "1, false, false, 580, 400)"
                sAttribute += (If((sAttribute = ""), "", Convert.ToChar(27).ToString())) & "onclick" & Convert.ToChar(7).ToString() & sVal
                ' ----------------------------------------------------------------------

                tr = New HtmlTableRow()
                'tr.Height = "22px";

                ' ---- Point Subject ---------------------------------------------------
                td = FrontObject.MakeTD(Trim(kvp.Value(0)) & ". ", True, 0, 0, "1%", "right", _
                 "top", sClass, sAttribute, sStyle)
                tr.Cells.Add(td)
                ' ----------------------------------------------------------------------

                ' ---- Point Subject ---------------------------------------------------
                td = FrontObject.MakeTD(Trim(kvp.Value(1)), True, 0, 0, "99%", "left", _
                 "top", sClass, sAttribute, sStyle)
                tr.Cells.Add(td)
                ' ----------------------------------------------------------------------
                tbl.Rows.Add(tr)
            Next
          
        End Sub

#Region " Terms of Service Agreement"
        Dim dTOS As Dictionary(Of String, ArrayList)

        Private Sub InitializeTOSDictionary()
            dTOS = New Dictionary(Of String, ArrayList)()
            TOSDictionaryItem("P01", "I", "Title, Proprietary Rights, & Trade Secrets", "")
            TOSDictionaryItem("P02", "II", "Support Boundaries", "")
            TOSDictionaryItem("P03", "III", "Data Integrity", "")
            TOSDictionaryItem("P04", "IV", "Acceptance & Acknowledgement Norms", "")
            TOSDictionaryItem("P05", "V", "Service Uptime Guarantee", "")
            TOSDictionaryItem("P06", "VI", "Customization Services", "")
            TOSDictionaryItem("P07", "VII", "Payment", "")
            TOSDictionaryItem("P08", "VIII", "Order Cancellation", "")
            TOSDictionaryItem("P09", "IX", "Refund Policy", "")
            TOSDictionaryItem("P10", "X", "Failure to Pay", "")
            TOSDictionaryItem("P11", "XI", "System and Network Security", "")
            TOSDictionaryItem("P12", "XII", "Suspension of Service or Cancellation", "")
            TOSDictionaryItem("P13", "XIII", "Prohibition of Adult Content", "")
            TOSDictionaryItem("P14", "XIV", "SPAM and Unsolicited Commercial Email (UCE)", "")
            TOSDictionaryItem("P15", "XV", "Fair-Use Resource Assignment", "")
            TOSDictionaryItem("P16", "XVI", "Limited Liability", "")
            TOSDictionaryItem("P17", "XVII", "Damage Control", "")
            TOSDictionaryItem("P18", "XVIII", "Applicable Law & Jurisdiction", "")
            TOSDictionaryItem("P19", "XIX", "Disclosure to Law Enforcement", "")
            TOSDictionaryItem("P20", "XX", "Severability", "")
            TOSDictionaryItem("P21", "XXI", "Indemnification", "")
            TOSDictionaryItem("P22", "XXII", "Miscellaneous Provisions", "")
        End Sub

        Private Sub TOSDictionaryItem(ByVal sKey As String, ByVal sNo As String, ByVal sSubject As String, ByVal sBody As String)
            Dim aTOS As New ArrayList()
            aTOS.Add(sNo)
            aTOS.Add(sSubject)
            aTOS.Add(sBody)
            dTOS.Add(sKey, aTOS)
        End Sub

#End Region

#Region " Client Side Script "

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            '' ---- C1 Window -------------------------------------------------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
