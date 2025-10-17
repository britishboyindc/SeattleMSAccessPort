/**
 * Created by peter on 10/16/2025.
 */

public with sharing class LoanFormService {
    Private InterestRate As Double, Payment As Currency, Principle As Currency, PaymentNumber As Integer
    Private EditCheck As Byte, nNoteMode As Integer, LoanNoteCheck As Byte, PastDueType As Integer, LateNumber As Integer
    Private FundSourceCheck As Byte
    Private Sub cIMP_AfterUpdate()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Impound Updated"
    TrackingReport
            End Sub
    Private Sub cLateChargeFee_AfterUpdate()
    If IsNull(cLateChargeFee) = True Or cLateChargeFee = "" Then cLateChargeFee = 0
    End Sub

    Private Sub cmdAuditConf_Click()
    Me.Recalc
            strToDate = Date

            If Me.fLoanMF = True Then
            DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")
    DoCmd.SetWarnings True

    DoCmd.OpenForm "frmAuditConfMF", , , "[nLoanID]=" & Me.nLoanID
            Else
    DoCmd.OpenForm "frmAuditConf", , , "[nLoanID]=" & Me.nLoanID
            End If


    End Sub

    Private Sub cmdCalculation_Click()
    Principle = Me.cLoanAmount
            InterestRate = Me.nInterestRate / 1200
    PaymentNumber = Me.nPaymentNumber

            Payment = Round(InterestRate * Principle / (1 - (1 + InterestRate) ^ -PaymentNumber), 2)
    Me.cPaymentDue = Payment

            Me.cmdCalculation.Visible = False
    End Sub
    Private Sub cmdCashPayment_Click()
    Me.Recalc
            CheckFundSource
            If FundSourceCheck = False Then
            MsgBox "Please Enter a Fundsource first before any fund drawing.", vbExclamation, "OH Loan"
            Exit Sub
            Else
            If Me.fLoanMF = True Then
            DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")
    DoCmd.SetWarnings True

    DoCmd.OpenForm "frmCashPaymentMF", , , "[nLoanID]=" & Me.nLoanID
            Else
    DoCmd.OpenForm "frmCashPayment", , , "[nLoanID]=" & Me.nLoanID
            End If
    End If
    End Sub
    Private Sub CheckFundSource()
    Dim OHLoan4 As Recordset, SQL4 As String
            SQL4 = "SELECT tblLoanFundSources.* FROM tblLoanFundSources WHERE nLoanID=" & Me.nLoanID & ""
    Set OHLoan4 = CurrentDb().OpenRecordset(SQL4, dbOpenDynaset, dbSeeChanges)
            If OHLoan4.EOF = True Then
            FundSourceCheck = False
            Else
    FundSourceCheck = True
    End If
    OHLoan4.Close
            Set OHLoan4 = Nothing

            End Sub
    Private Sub cmdCopyAddress_Click()
    Dim OHLoan1 As Recordset, SQL1 As String
            SQL1 = "SELECT qryLoanAddress.* FROM qryLoanAddress WHERE nLoanID=" & Me.nLoanID & ""
    Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

            If OHLoan1.EOF = True Then
            Exit Sub
            Else
    Me.sAddress = OHLoan1!sAddress1 & " " & OHLoan1!sAddress2
            Me.sCity = OHLoan1!sCity
            Me.sState = OHLoan1!sState
            Me.sZipCode = OHLoan1!sZipCode
            End If

    OHLoan1.Close
            Set OHLoan1 = Nothing

            Me.cmdCopyAddress.Visible = False
    End Sub
    Private Sub cmdDeleteNote_Click()
    Dim NoteID As Integer
            If IsNull(Me.ListNotes.Value) = True Then
            MsgBox "You did not select any NOTE to DELETE."
            Else
    NoteID = Me.ListNotes.Value
            Dim x As Integer
            x = MsgBox("Are you sure you want to delete this NOTE ?", vbYesNo + vbQuestion, "OH LSDB")
            If x = 6 Then
            Dim rst1 As Recordset, SQL1 As String
            SQL1 = "SELECT tblLoanNotes.* FROM tblLoanNotes WHERE nNoteID = " & NoteID & ""
    Set rst1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)
            If rst1.EOF = True Then
            Exit Sub
            Else
    rst1.Delete
            End If

    rst1.Close
            Set rst1 = Nothing

            sApplication = "Loan Notes"
    LoanID = Me.nLoanID
            sTrackingAction = "Delete Project Note"
    TrackingReport

            Form_frmLoan.ListNotes.Requery
            Forms!frmLoan!fsubLoan_Notes.Form.Requery
            End If
    End If
    End Sub

    Private Sub cmdEdit_Click()
    Me.AllowEdits = True
    EditCheck = True
    Me.cmdEdit.Caption = "Allow Edit"

            If AdminPass = True Then
            Me.cPrincipalBalance.Locked = False
    Me.cTotalPayment.Locked = False
    Me.cTotalInterest.Locked = False
    End If


            '    Me.fsubLoan_FundSources.Form.AllowEdits = True
            '    Me.fsubLoan_FundSources.Form.AllowAdditions = True

    Form_fsubLoan_LoanPayment.cmdDeleteLast.Enabled = True
    Form_fsubLoan_CashPayment.cmdDeleteLast.Enabled = True
    Form_fsubLoan_FundSources.cmdFund.Enabled = True

    Me.fsubLoan_Insurance.Form.AllowEdits = True
    Me.fsubLoan_Insurance.Form.AllowAdditions = True
    Me.fsubLoan_Insurance.Form.AllowDeletions = True
    End Sub
    Private Sub cmdLabelDateClear_Click()
    txtFrom = ""
    txtEnd = ""
    End Sub
    Private Sub cmdMenu_Click()
    DoCmd.Close
            End Sub
    Private Sub cmdPastDue1_Click()
    PastDueType = 1
    OpenWordDocument
            End Sub
    Private Sub cmdPastDue2_Click()
    PastDueType = 2
    OpenWordDocument
            End Sub
    Private Sub cmdPastDue3_Click()

    Select Case MortgageCode
            Case 2
            If day(Date) >= day(Me.dLastPayment + Me.nGracePeriodDays) Then
            LateNumber = DateDiff("m", (Me.dLastPayment + Me.nGracePeriodDays), Date)
            Else
    LateNumber = DateDiff("m", (Me.dLastPayment + Me.nGracePeriodDays), Date) - 1
    End If
    Case 4
            If day(Date) >= day(Me.dLastPayment + Me.nGracePeriodDays) Then
            LateNumber = DateDiff("yyyy", (Me.dLastPayment + Me.nGracePeriodDays), Date)
            Else
    LateNumber = DateDiff("yyyy", (Me.dLastPayment + Me.nGracePeriodDays), Date) - 1
    End If
    Case 6
            If day(Date) >= day(Me.dLastPayment + Me.nGracePeriodDays) Then
            LateNumber = DateDiff("q", (Me.dLastPayment + Me.nGracePeriodDays), Date)
            Else
    LateNumber = DateDiff("q", (Me.dLastPayment + Me.nGracePeriodDays), Date) - 1
    End If
    End Select

    PastDueType = 3
    OpenWordDocument
            End Sub

    Private Sub cmdPastDue4_Click()

    Select Case MortgageCode
            Case 3
            If day(Date) >= day(Me.dNextDuePayment) Then
            LateNumber = DateDiff("m", (Me.dNextDuePayment), Date) + 1
            Else
    LateNumber = DateDiff("m", (Me.dNextDuePayment), Date)
    End If
    Case 1
            If day(Date) >= day(Me.dNextDuePayment) Then
            LateNumber = DateDiff("yyyy", (Me.dNextDuePayment), Date) + 1
            Else
    LateNumber = DateDiff("yyyy", (Me.dNextDuePayment), Date)
    End If
    End Select


    PastDueType = 4
    OpenWordDocument

            End Sub

    Private Sub cmdPayment_Click()
    Me.Recalc
            If Me.fLoanMF = True Then
            DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")
    DoCmd.SetWarnings True

    DoCmd.OpenForm "frmLoanPaymentMF", , , "[nLoanID]=" & Me.nLoanID
            Else
    DoCmd.OpenForm "frmLoanPayment", , , "[nLoanID]=" & Me.nLoanID
            End If
    End Sub
    Private Sub cmdPaymentSchedule_Click()
    PaymentSchedule
            End Sub
    Private Sub PaymentSchedule()
    Principle = Me.cLoanAmount
            InterestRate = Me.nInterestRate / 1200
    PaymentNumber = Me.nPaymentNumber

            DoCmd.SetWarnings False
    DoCmd.OpenQuery "qryPaymentScheduleDelete"
    DoCmd.SetWarnings True

    Dim OHloan As Recordset, i As Integer, PrincipalBalance As Currency, Interest As Currency, InterestTotal As Currency
            Set OHloan = CurrentDb().OpenRecordset("tblPaymentSchedule", dbOpenDynaset, dbSeeChanges)
    i = 0
    PrincipalBalance = Principle
            InterestTotal = 0
    For i = 1 To PaymentNumber
    OHloan.AddNew
            OHloan!dPaymentDate = DateAdd("m", i - 1, Me.dFirstPayment)

    OHloan!sLoanID = Me.sLoanID
            OHloan!nMonth = i
            OHloan!nRemainingMonth = PaymentNumber - i
            OHloan!cPayment = Me.cPaymentDue
            Interest = Round(PrincipalBalance * InterestRate, 2)
    OHloan!cInterest = Interest
            OHloan!cPrincipal = Me.cPaymentDue - Interest

            PrincipalBalance = PrincipalBalance - (Me.cPaymentDue - Interest)
    OHloan!cPrincipalBalance = PrincipalBalance
            OHloan!cPaymentTotal = Me.cPaymentDue * i
            InterestTotal = InterestTotal + Interest
    OHloan!cInterestTotal = InterestTotal
            OHloan.Update
            Next i
            OHloan.Close
            Set OHloan = Nothing
            DoCmd.OutputTo acOutputQuery, "qryPaymentScheduleExport", acFormatXLS, "Payment Schedule log.xls", -1
    End Sub
    Private Sub cmdPayOff_Click()
    Me.Recalc
            If Me.fLoanMF = True Then
            DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")
    DoCmd.SetWarnings True

    DoCmd.OpenForm "frmPayOffMF", , , "[nLoanID]=" & Me.nLoanID
            Else
    DoCmd.OpenForm "frmPayOff", , , "[nLoanID]=" & Me.nLoanID
            End If
    End Sub
    Private Sub cmdPrint_Click()
    Me.Refresh
            If Me.fLoanMF = True Then
            DoCmd.OpenReport "rpt3LoanMF", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
            Else
    DoCmd.OpenReport "rpt3Loan", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End If
    End Sub
    Private Sub cmdPrint1098_Click()
    DoCmd.OpenReport "rpt111098_Loan", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End Sub
    Private Sub cmdPrint1098TwoLineAddress_Click()
    DoCmd.OpenReport "rpt111098_LoanTwoLineAddress", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End Sub
    Private Sub cmdPrint1099A_Click()
    DoCmd.OpenReport "rpt111099A_Loan", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End Sub

    Private Sub cmdPrintCoupon_Click()
    Me.Recalc
            DoCmd.OpenForm "frmCoupon", , , "[nLoanID]=" & Me.nLoanID
            End Sub
    Private Sub cmdPrintEnvelope_Click()
    DoCmd.OpenReport "rpt22Envelope", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End Sub

    Private Sub cmdPrintLoanLossReview_Click()
    PastDueType = 5
    OpenWordDocument
            End Sub

    Private Sub cmdPrintPastDueLetter_Click()
    cmdPastDue1.Visible = True
    cmdPastDue2.Visible = True
    cmdPastDue3.Visible = True
    cmdPastDue4.Visible = True

            '    DoCmd.OpenReport "rpt14PastDue", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End Sub
    Private Sub cmdPrintProjectByDate_Click()
    Me.Refresh
            If Me.fLoanMF = True Then
            DoCmd.OpenReport "rpt3LoanMF", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
            Else
    DoCmd.OpenReport "rpt3LoanByDate", acViewPreview, , "[nLoanID] = " & Me.nLoanID & ""
    End If
    End Sub
    Private Sub cmdShowInsurance_Click()
    AddingLoanInsurance
            End Sub

    Private Sub CombLoanType_AfterUpdate()
    If IsNull(Me.CombLoanType.Column(1)) = True Or Me.CombLoanType.Column(1) = "" Then
            MortgageCode = 1
            Else
    MortgageCode = Me.CombLoanType.Column(1)

    sApplication = "Change Loan Type"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Type Change to: " & Me.CombLoanType
            TrackingReport

    End If
    End Sub


    Private Sub cmdCheckSubforms_Click()
    Dim ctl As Control
            Dim msg As String
            Dim found As Boolean
            Dim pg As Page

            Set pg = Me.TabCtl460.Pages(Me.TabCtl460.Value)
    msg = ""
    found = False

    For Each ctl In pg.Controls
            If ctl.ControlType = acSubform Then
    msg = msg & ctl.Name & vbCrLf
            found = True
    End If
    Next ctl

            If found Then
    MsgBox "Subforms on tab '" & pg.Caption & "':" & vbCrLf & msg
            Else
    MsgBox "No subforms on this page. So look at " & Me.Name
            End If
    End Sub


    Private Sub cPaymentDue_AfterUpdate()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Payment Change to " & Me.cPaymentDue
            TrackingReport
    End Sub
    Private Sub cReconveyanceFee_AfterUpdate()
    If IsNull(cReconveyanceFee) = True Or cReconveyanceFee = "" Then cReconveyanceFee = 0
    End Sub
    Private Sub cReturnedCheckFee_AfterUpdate()
    If IsNull(cReturnedCheckFee) = True Or cReturnedCheckFee = "" Then cReturnedCheckFee = 0
    End Sub
    Private Sub cUnpaidLateChargeFee_AfterUpdate()
    If IsNull(cUnpaidLateChargeFee) = True Or cUnpaidLateChargeFee = "" Then cUnpaidLateChargeFee = 0
    End Sub
    Private Sub cUnpaidReturnedCheckFee_AfterUpdate()
    If IsNull(cUnpaidReturnedCheckFee) = True Or cUnpaidReturnedCheckFee = "" Then cUnpaidReturnedCheckFee = 0
    End Sub

    Private Sub dLoanEnd_AfterUpdate()

    If IsNull(Me.dLastPayment) Then Me.dLastPayment = Me.dLoanEnd
            If IsNull(Me.dNextDuePayment) Then Me.dNextDuePayment = Me.dLoanEnd

            sApplication = "Change Loan Maturity Date"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Maturity Date Change to: " & Me.dLoanEnd
            TrackingReport

    End Sub
    Private Sub dLoanStart_AfterUpdate()
    If IsNull(Me.dFirstPayment) Then Me.dFirstPayment = Me.dLoanStart

            sApplication = "Change Loan Note Date"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Note Date Change to: " & Me.dLoanStart
            TrackingReport
    End Sub

    Private Sub fInactiveLoan_AfterUpdate()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "InActive Checked"
    TrackingReport
            End Sub
    Private Sub fNotActive_AfterUpdate()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Cancellation"
    TrackingReport
            End Sub
    Private Sub Form_AfterUpdate()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Detail Updated"
    TrackingReport
            End Sub
    Private Sub Form_Close()

    Select Case K1
            Case 1
            If IsLoaded("frmCustomer") Then
            Forms!frmCustomer.Form.Recalc
            Forms("frmCustomer").Visible = True
    End If
    Case 2
            If IsLoaded("frmMenu_LoanSearch") Then
            Forms!frmMenu_LoanSearch.Form.Recalc
            Forms("frmMenu_LoanSearch").Visible = True
    End If
    Case 3
            If IsLoaded("frmMenu_PendingPayment") Then
            Forms!frmMenu_PendingPayment.Form.Recalc
            Forms!frmMenu_PendingPayment.Form.lblCount.Caption = Forms!frmMenu_PendingPayment.Form.LoanList.ListCount
            Forms("frmMenu_PendingPayment").Visible = True
    End If
    Case 4
            If IsLoaded("frmMenu_ActionRequired") Then
            '            Forms!frmMenu_ActionRequired.Form.Recalc
    Forms("frmMenu_ActionRequired").Visible = True
    End If
    Case 5
            If IsLoaded("frmUtility_LoanPayment") Then
            Forms!frmUtility_LoanPayment.Form.Recalc
            Forms("frmUtility_LoanPayment").Visible = True
    End If
    Case 6
            If IsLoaded("frmUtility_TrackingReport") Then
            Forms("frmUtility_TrackingReport").Visible = True
    End If

    End Select

    K1 = 0
    End Sub
    Private Sub Form_Current()

    CheckLoanNote

            If LoanNoteCheck = True Then
            LabelNoteCheck.Visible = True
            '    LabelNoteCheck.Caption = "See Notes Tab"
            Else
    LabelNoteCheck.Visible = False
            '    LabelNoteCheck.Caption = ""
    End If

            If Me.dLoanEnd < Me.dNextDuePayment Then
    LabelNextPaymentCheck.Visible = True
            Else
    LabelNextPaymentCheck.Visible = False
    End If

    End Sub
    Private Sub Form_Load()
    Me.Caption = Me.Caption & " --- " & Me.Name

            If ProgramType = "SF" Then Me.sADType.Visible = True Else Me.sADType.Visible = False

            If ProgramType = "HB" Then
            Dim OHLoan6 As Recordset, SQL6 As String
            SQL6 = "SELECT tblInsurance.* FROM tblInsurance WHERE nLoanID = " & Me.nLoanID & ""
    Set OHLoan6 = CurrentDb().OpenRecordset(SQL6, dbOpenDynaset, dbSeeChanges)

            If OHLoan6.EOF Then
    Me.cmdShowInsurance.Visible = True
    End If

    OHLoan6.Close
            Set OHLoan6 = Nothing
            Else
    Me.cmdShowInsurance.Visible = False
    End If

    LoanName = Me.sLoanID
            strFromDate = Me.txtFrom
    strToDate = Me.txtEnd
            End Sub
    Private Sub Form_Open(Cancel As Integer)
    MultiFundLoan = fLoanMF

            If IsNull(Me.CombLoanType.Value) = True Or Me.CombLoanType.Value = "" Then
            MortgageCode = 1
            Else
    MortgageCode = Me.CombLoanType.Column(1)
    End If

            If cUnpaidReturnedCheckFee = 0 Then cUnpaidReturnedCheckFee.ForeColor = 0 Else cUnpaidReturnedCheckFee.ForeColor = 255
            If cUnpaidLateChargeFee = 0 Then cUnpaidLateChargeFee.ForeColor = 0 Else cUnpaidLateChargeFee.ForeColor = 255
            If IsNull(Me.cPaymentDue) = True And MortgageCode = "2" Then cmdCalculation.Visible = True Else cmdCalculation.Visible = False
            If IsNull(Me.sAddress) = True Then cmdCopyAddress.Visible = True Else cmdCopyAddress.Visible = False
            If Me.cIMP = 0 Then TxtIMP.Visible = False Else TxtIMP.Visible = True

            If LoanPass = True Then Me.cmdEdit.Visible = True Else Me.cmdEdit.Visible = False
            If LoanPass = True Then Me.cmdPayment.Visible = True Else Me.cmdPayment.Visible = False
            If LoanPass = True Then Me.fLoanPayment.Visible = True Else Me.fLoanPayment.Visible = False
            If LoanPass = True Then Me.LabelLoanPaymentStatus.Visible = True Else Me.LabelLoanPaymentStatus.Visible = False

            If LoanPass = True Then
            If Me.fLoanPayment = True Then
            Me.cmdCashPayment.Visible = False
    Me.CombLoanType.Locked = True
    Me.nInterestRate.Locked = True
    Me.nLoanDaysInYear.Locked = True
            Else
    Me.cmdCashPayment.Visible = True
    Me.CombLoanType.Locked = False
    Me.nInterestRate.Locked = False
    Me.nLoanDaysInYear.Locked = False
    End If

            Else
    Me.cmdCashPayment.Visible = False
    Me.CombLoanType.Locked = True
    Me.nInterestRate.Locked = True
    Me.nLoanDaysInYear.Locked = True
    End If
            If AdminPass = True Then Me.cTotalPayment.Visible = True Else Me.cTotalPayment.Visible = False
            If AdminPass = True Then Me.cTotalInterest.Visible = True Else Me.cTotalInterest.Visible = False
            '    If AdminPass = True Then Me.LabelTotalPayment.Visible = True Else Me.LabelTotalPayment.Visible = False
            '    If AdminPass = True Then Forms!frmLoan!fsubLoan_LoanPayment.Form!cmdDeleteLast.Visible = True Else Forms!frmLoan!fsubLoan_LoanPayment.Form!cmdDeleteLast.Visible = False

    Select Case MortgageCode
            Case 1, 3
    Me.cmdPaymentSchedule.Visible = False
    Case 2, 4
            If LoanPass = True Then Me.cmdPaymentSchedule.Visible = True Else Me.cmdPaymentSchedule.Visible = False
    End Select

    End Sub
    Private Sub ActivityTracking()
    sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Detail Edited"
    TrackingReport
            End Sub
    Private Sub ListNotes_AfterUpdate()
    Forms!frmLoan!fsubLoan_NotesNew.Form.Visible = False
    Forms!frmLoan!fsubLoan_Notes.Form.Visible = True
    Me.cmdDeleteNote.Visible = True
    End Sub
    Private Sub ListNotes_Click()
    Me.fsubLoan_Notes.Requery
            End Sub
    Private Sub ListNotes_GotFocus()
    If EditCheck = False Then Me.AllowEdits = True
    End Sub
    Private Sub ListNotes_LostFocus()
    If EditCheck = False Then
            Me.AllowEdits = False
    End If

            If Me.ListNotes.Column(4) = "Watch List Report" Then
            '    Forms!frmLoan!fsubLoan_NotesNew.Form.Visible = True
    Forms!frmLoan!fsubLoan_Notes.Form.Visible = True
            '    Forms!frmLoan!fsubLoan_Notes.Form.

            Else

    Forms!frmLoan!fsubLoan_NotesNew.Form.Visible = True
    Forms!frmLoan!fsubLoan_Notes.Form.Visible = False
    End If

    End Sub
    Private Sub nInterestRate_AfterUpdate()
    nInterestRateMonthly = Format((nInterestRate / 12), "##0.0000")
    nInterestRateDaily = Format((nInterestRate / nLoanDaysInYear), "##0.0000")

    sApplication = "Change Loan Interest Rate"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Interest Rate Change to: " & Me.nInterestRate
            TrackingReport
    End Sub
    Private Sub nLoanDaysInYear_AfterUpdate()
    sApplication = "Change Loan Days In Year"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Days Change to: " & Me.nLoanDaysInYear
            TrackingReport
    End Sub

    Private Sub nPaymentNumber_AfterUpdate()
    If Me.nPaymentNumber = "1" Then
            Me.dFirstPayment = Me.dLoanEnd
            Me.dNextDuePayment = Me.dLoanEnd
            End If
    End Sub
    Private Sub AddingLoanAttachment()
    Dim OHLoan2 As Recordset, SQL2 As String
            SQL2 = "SELECT tblLoanAttachment.* FROM tblLoanAttachment WHERE nLoanID=" & Me.nLoanID & ""
    Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
            If OHLoan2.EOF = True Then
            OHLoan2.AddNew
            OHLoan2!nLoanID = Me.nLoanID
            OHLoan2!dEnterDate = Now
            OHLoan2.Update
            Else
            Exit Sub
            End If
    OHLoan2.Close
            Set OHLoan2 = Nothing

            End Sub
    Private Sub AddingLoanAttachmentOne()
    Dim OHLoan7 As Recordset, SQL7 As String
            SQL7 = "SELECT tblLoanAttachment_One.* FROM tblLoanAttachment_One WHERE nLoanID=" & Me.nLoanID & ""
    Set OHLoan7 = CurrentDb().OpenRecordset(SQL7, dbOpenDynaset, dbSeeChanges)
            If OHLoan7.EOF = True Then
            OHLoan7.AddNew
            OHLoan7!nLoanID = Me.nLoanID
            OHLoan7!dEnterDate = Now
            OHLoan7.Update
            Else
            Exit Sub
            End If
    OHLoan7.Close
            Set OHLoan7 = Nothing

            End Sub
    Private Sub nTaxID_AfterUpdate()
    AddingLoanAttachment
            End Sub

    Private Sub sAttachment_Click()
    AddingLoanAttachment
            End Sub
    Private Sub sAttachmentOne_Click()
    AddingLoanAttachmentOne
            End Sub

    Private Sub sAttachmentOne_DblClick(Cancel As Integer)
    AddingLoanAttachmentOne
            End Sub

    Private Sub sAttachmentOne_GotFocus()
    AddingLoanAttachmentOne
            End Sub

    Private Sub sLateChargeType_AfterUpdate()
    If Me.sLateChargeType.Column(1) = 5.5 Then cLateChargeFee = "5.5"
            If Me.sLateChargeType.Column(1) = 0 Then cLateChargeFee = 0
            If Me.sLateChargeType.Column(1) = 3 Then cLateChargeFee = Format(cPaymentDue * 0.03, "##0.00")
            If Me.sLateChargeType.Column(1) = 5 Then cLateChargeFee = Format(cPaymentDue * 0.05, "##0.00")
    End Sub
    Private Sub sLoanID_AfterUpdate()
    Dim OHloan As Recordset, SQL As String
            SQL = "SELECT tblLoan.* FROM tblLoan WHERE sLoanID='" & Me.sLoanID & "'"
    Set OHloan = CurrentDb().OpenRecordset(SQL, dbOpenDynaset, dbSeeChanges)

            If OHloan.EOF = True Then
            Exit Sub
            Else
    MsgBox "Oops! This loan number is already being used.", vbExclamation, "OH Loan"
    Me.Undo
            Exit Sub
            End If

    OHloan.Close
            Set OHloan = Nothing
            End Sub
    Private Sub sLoanStatus_AfterUpdate()
    If Me.sLoanStatus = "2" Then
            Me.dLoanCloseDate = Date

            sApplication = "Loan Detail"
    LoanID = Me.nLoanID
            sTrackingAction = "Loan Paid Off"
    TrackingReport
            Else
    Me.dLoanCloseDate = ""
    End If
    End Sub
    Private Sub CheckLoanNote()
    Dim OHloan3 As Recordset, SQL3 As String
            SQL3 = "SELECT tblLoanNotes.* FROM tblLoanNotes WHERE nLoanID = " & Me.nLoanID & ""
    Set OHloan3 = CurrentDb().OpenRecordset(SQL3, dbOpenDynaset, dbSeeChanges)

            If OHloan3.EOF Then
    LoanNoteCheck = False
            Else
    LoanNoteCheck = True
    End If

    OHloan3.Close
            Set OHloan3 = Nothing
            End Sub
    Private Sub txtEnd_AfterUpdate()
    Dim MyYear As String, MyMonth As String, MyDay As String, NewDate As String
            If txtEnd < txtFrom Then
    MyYear = year(txtEnd)
    MyMonth = Month(txtEnd)
    MyDay = day(txtEnd)
    NewDate = MyMonth & "/" & MyDay & "/" & "20" & Right(MyYear, 2)
    txtEnd = NewDate
            End If

    strToDate = Me.txtEnd
            End Sub
    Private Sub txtEnd_GotFocus()
    Me.AllowEdits = True
    End Sub
    Private Sub txtEnd_LostFocus()
    Me.AllowEdits = False
    End Sub
    Private Sub txtFrom_AfterUpdate()
    strFromDate = Me.txtFrom
            End Sub
    Private Sub txtFrom_GotFocus()
    Me.AllowEdits = True
    End Sub
    Private Sub txtFrom_LostFocus()
    Me.AllowEdits = False
    End Sub
    Private Sub OpenWordDocument()
    Dim dTodayDate As String, BorrowCoBorrowName As String
            If IsNull(TxtToday) = True Then dTodayDate = Format(Date, "mmmm dd, yyyy") Else dTodayDate = Format(TxtToday, "mmmm dd, yyyy")
    'dTodayDate = Format(TxtToday, "mmmm dd, yyyy")

    If IsNull(Me![CoCustomerName]) = True Then
            BorrowCoBorrowName = Me![BorrowName]
            Else
    BorrowCoBorrowName = Me![BorrowName] & "  & " & Me![CoCustomerName]
    End If

            On Error GoTo ErrorHandler

            Dim appWord As Word.Application
            Dim docs As Word.Documents
            Dim strLetter As String
            Dim prps As Object
            Dim strDate As String
            Dim fso As New Scripting.FileSystemObject
            Dim fil As Scripting.File
            Dim strTemplate As String
            Dim strTemplatePath As String
            Dim strTemplateNameAndPath As String
            Dim doc As Word.Document
            Dim strTitle As String
            Dim strPrompt As String

            strDate = CStr(Date)
    Set appWord = GetObject(, "Word.Application")
    strTemplatePath = appWord.Options.DefaultFilePath(wdUserTemplatesPath)
    Debug.Print "Template path: " & strTemplatePath
            strTemplatePath = "N:\OH_Database\LSDB\Documents\"
            '   strTemplatePath = "C:\ABC\"

    Select Case PastDueType
            Case 1
    strLetter = "LatePaymentLetter1.dotx"
    Case 2
    strLetter = "LatePaymentLetter2.dotx"
    Case 3
    strLetter = "LatePaymentLetter3.dotx"
    Case 4
    strLetter = "LatePaymentLetter4.dotx"
    Case 5
    strLetter = "LoanLossReview.dotx"
    End Select

    strTemplateNameAndPath = strTemplatePath & strLetter
            Debug.Print "Template and path: " & strTemplateNameAndPath

            On Error Resume Next

            Set fil = fso.GetFile(strTemplateNameAndPath)
    If fil Is Nothing Then
    strPrompt = "Can't find " & strLetter & " in " _
            & strTemplatePath & "; canceling"
    MsgBox strPrompt, vbCritical + vbOKOnly
            GoTo ErrorHandlerExit
            End If

            On Error GoTo ErrorHandler

            Set docs = appWord.Documents
            Set doc = docs.Add(strTemplateNameAndPath)

    Set prps = doc.CustomDocumentProperties

    Dim LateChargeFee As String
            Dim PaymentDue As String
            Dim NextPaymentDate As String
            Dim PaymentDueAmt As String

            LateChargeFee = "$ " & Nz(Format(Me.cLateChargeFee, "##0.00"))

    Select Case PastDueType
            Case 1
    PaymentDueAmt = "$ " & Nz(Format(Me.cPaymentDue, "##0.00"))
    PaymentDue = "$ " & Nz(Format(Me.cPaymentDue + Me.cLateChargeFee, "##0.00"))
    Case 2
    PaymentDueAmt = "$ " & Nz(Format(Me.cPaymentDue, "##0.00"))
    PaymentDue = "$ " & Nz(Format((Me.cPaymentDue + Me.cLateChargeFee) * 2, "##0.00"))
    NextPaymentDate = DateAdd("m", 2, Me.dLastPayment)
    LateChargeFee = "$ " & Nz(Format((Me.cLateChargeFee + Me.cLateChargeFee), "##0.00"))
    Case 3
            If LateNumber > 0 Then
            LateChargeFee = "$ " & Nz(Format((Me.cPaymentDue + Me.cLateChargeFee) * LateNumber, "##0.00"))
    Else
    LateChargeFee = "$ " & Nz(Format(0, "##0.00"))
    End If
            If cPrincipalBalance > 10000 Then PaymentDue = "the Seattle City Attorney's Office" Else PaymentDue = "a Collections Agency"
    NextPaymentDate = DateAdd("m", 2, Me.dLastPayment)
    PaymentDueAmt = DateAdd("m", 3, Me.dLastPayment)
    Case 4
    PaymentDueAmt = "$ " & Nz(Format(Me.cPaymentDue, "##0.00"))
    PaymentDue = "$ " & Nz(Format(Me.cPaymentDue * LateNumber, "##0.00"))
    NextPaymentDate = DateAdd("yyyy", LateNumber, Me.dLastPayment)
    Case 5
    PaymentDueAmt = "$ " & Nz(Format(Me.cPaymentDue, "##0.00"))
    PaymentDue = "$ " & Nz(Format(Me.cPrincipalBalance, "##,##0.00"))
    NextPaymentDate = Me.dLoanStart
            End Select

            With prps
            .Item("TodayDate").Value = Nz(dTodayDate)
    '      .Item("BorrowerName").Value = Nz(Me![BorrowName])
    .Item("BorrowerName").Value = Nz(BorrowCoBorrowName)
    .Item("Address").Value = Nz(Me![Address])
    .Item("AddressCityState").Value = Nz(Me![sCity] & ", " & Me![sState] & " " & Me![sZipCode])
    .Item("LoanID").Value = Nz(Me![sLoanID])
    .Item("LateFee").Value = LateChargeFee
            .Item("PaymentDate").Value = Nz(Me![dNextDuePayment])
    .Item("NextPaymentDate").Value = Nz(NextPaymentDate)
    .Item("PaymentDue").Value = PaymentDue
            .Item("PaymentDueAmt").Value = PaymentDueAmt

            If ProgramType = "HB" Then
            .Item("OHPhone").Value = "(206) 684-9252"
            .Item("OHEmail").Value = "Sandy.Wolff@seattle.gov"
            .Item("OHName").Value = "Sandy Wolff"
            .Item("OHTitle").Value = "Homebuyer Specialist"
            .Item("OHProgram").Value = "Homebuyer"
            Else
            .Item("OHPhone").Value = "(206) 684-0458"
            .Item("OHEmail").Value = "Paula.Wolfe@seattle.gov"
            .Item("OHName").Value = "Paula Wolfe"
            .Item("OHTitle").Value = "Lending Unit"
            .Item("OHProgram").Value = "Home Repair"
    End If

    End With

    With appWord
            .Visible = True
            .Activate
            .Selection.WholeStory
            .Selection.Fields.Update
            .Selection.MoveDown Unit:=wdLine, Count:=1
    End With

    ErrorHandlerExit:
            Exit Sub

            ErrorHandler:
            If Err = 429 Then
            'Word is not running; open Word with CreateObject
    Set appWord = CreateObject("Word.Application")
    Resume Next
            Else
    MsgBox "Error No: " & Err.Number & "; Description: " & Err.Description
            Resume ErrorHandlerExit
            End If

    End Sub
    Private Sub AddingLoanInsurance()
    Dim OHLoan5 As Recordset, SQL5 As String
            SQL5 = "SELECT tblInsurance.* FROM tblInsurance WHERE nLoanID=" & Me.nLoanID & ""
    Set OHLoan5 = CurrentDb().OpenRecordset(SQL5, dbOpenDynaset, dbSeeChanges)
            If OHLoan5.EOF = True Then
            OHLoan5.AddNew
            OHLoan5!nLoanID = Me.nLoanID
            OHLoan5!dEnterDate = Now
            OHLoan5.Update
            Else
            Exit Sub
            End If
    OHLoan5.Close
            Set OHLoan5 = Nothing

            End Sub

    Private Sub TxtToday_GotFocus()
    Me.AllowEdits = True
    End Sub

    DoCmd.OpenQuery ("qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")

            "qryLoanSubFundDelete")
    DoCmd.OpenQuery ("qryLoanSubFundPending")

    DELETE tblLoanSubFund.*
    FROM
            tblLoanSubFund;

    SELECT tblLoanFundSources.nLoanID, tblLoanFundSources.sFund, tblLoanFundSources.sFundingSourceDescription, tblLoanFundSources.sSubfund, tblLoanFundSources.sSubfundDescription, tblLoanFundSources.cPrincipalBalance
            FROM tblLoanFundSources
            WHERE (((tblLoanFundSources.nLoanID)=[Forms]![frmLoan]![nLoanID]));



}