/**
 * Created by peter on 10/15/2025.
 */

public with sharing class LoanPaymentService {

    private Currency PaymentDue;
    private Currency LoanBalance;
    private Date PaidToDate;
    private Double InterestRate;
    private Currency LoanInterest;
    private Currency LoanPrincipal;
    private Integer GraceDays;
    private Integer nMonth;
    private Date LastPaymentDate;
    private Boolean LateChargeFeeCheck;
    private Currency LoanInterestAccrual;
    private Currency OldInterestAccrual;
    private Currency NewLoanInterestAccrual;
    private Currency BeforeLateChargeFee;
    private Currency BeforeReturnedCheckFee;
    private Currency BeforeUnpaidLateChargeFee;
    private Currency UnpaidReturnedCheckFeeHistory;
    private Currency UnpaidLateChargeFeeHistory;
    private Currency InterestAccrual;
    private Double Days;
    private Double LoanPaymentID;
    private Currency ImpoundBalance;
    private Integer CombPaymentType;

    Currency txtTotalAmount //Payment Received on Form
    //txtPaidToDate = Paid to Date on Form
    //txtLateChargeFee is Late Charge Fee on Form
    //txtReturnedCheckFee
    //txtPaymentReceivedDate = 'Received Date'

    //txtInterest
    //txtPrincipal
    //txtPaidToDte

    //txtUnpaidLateChargeFee = Late Fee Remaining on Form

    //txtNetBalance = Payment Balance


    //1;"Payment";2;
    // "Impound";3;
    // "NSF Fee";4;
    // "Return Check";5
    // ;"Curtailment";6
    // ;"Payoff";7;
    // "Write Off"

    private Integer MortgageCode;

    /*sTypeMortgage	    nMortgageCode	nMonth
    MORTGAGE MONTHLY	2	            360
    INT ONLY-L ANNUALLY	1	            1
    MORTGAGE ANNUALLY	4	            360
    INT ONLY-L MONTHLY	3	            1
    MORTGAGE QUARTERLY	6	            360*/

    //Form Query
   /* SELECT
            tblLoan.nLoanID,
    tblLoan.sLoanID,
    IIf(
            IsNull([CoCustomerName]),
    [CustomerName],
            ([CustomerName] & " & " & [CoCustomerName])
            ) AS Name,
    IIf(
            IsNull([sFirstName]),
    [sLastName],
            (
            [sLastName] & ", " & [sFirstName] & " " & [sMiddleInitial]
            )
            ) AS CustomerName,
    IIf(
            IsNull([sCoBorrowerLastName]),
    [sCoBorrowerFirstName],
            (
            [sCoBorrowerLastName] & ", " & [sCoBorrowerFirstName]
            )
            ) AS CoCustomerName,
    tblLoan.sProjectName,
    tblLoan.sAddress,
    tblLoan.sCity,
    tblLoan.sState,
    tblLoan.sZipCode,
    tblLoan.sLoanType,
    tblLoan.cLoanAmount,
    tblLoan.cLateChargeFee,
    tblLoan.cReturnedCheckFee,
    tblLoan.cIMP,
    tblLoan.dFirstPayment,
    tblLoan.dLastPayment,
    tblLoan.dNextDuePayment,
    tblLoan.cPaymentDue,
    tblLoan.cTotalPayment,
    tblLoan.cTotalInterest,
    tblLoan.cPrincipalBalance,
    tblLoan.cUnpaidReturnedCheckFee,
    tblLoan.cUnpaidLateChargeFee,
            (
            [cUnpaidReturnedCheckFee] + [cUnpaidLateChargeFee]
            ) AS cTotalChargeBalance,
    tblLoan.nPaymentNumber,
    tblLoan.nInterestRate,
    tblLoan.nInterestRateMonthly,
    tblLoan.nGracePeriodDays,
    tblLoan.nPrepaymentGracePeriodDays,
    tblLoan.cReconveyanceFee,
    tblLoan.nLoanDaysInYear,
    tblLoan.nInterestRateDaily,
    tblLoan.dLoanStart,
    tblLoan.dLoanEnd,
    IIf(
            IsNull([nInterestRate]),
    "NA",
    Format([nInterestRate] / 100, 'Percent')
            ) AS Rate,
    tblLoanFundSources.sSubfund,
    tblLoan.sLateChargeType
    FROM
            (
                    tblLoan
                    INNER JOIN tblCustomer ON tblLoan.nCustomerID = tblCustomer.nCustomerID
            )
    INNER JOIN tblLoanFundSources ON tblLoan.nLoanID = tblLoanFundSources.nLoanID
            WHERE
            (((tblLoan.fLoanMF) = False));
    */



    Private void Form_Open() {
        Payment();
        CheckPaymentNotice();
        OpenPage();
    }

    Private void Payment() {
        txtInterest.Visible = True
        txtPrincipal.Visible = True
        txtPaidToDate.Visible = True
        txtLateChargeFee.Visible = True
        txtReturnedCheckFee.Visible = True
        txtReconveyanceFee.Visible = True
        txtUnpaidReturnedCheckFee.Visible = False
        txtUnpaidLateChargeFee.Visible = True
        txtNetBalance.Visible = True
        TxtIMP.Visible = False
        txtNotes.Visible = True
    }

    Private void CheckPaymentNotice() {
        Dim OHLoan6 As Recordset, SQL6 As String
        SQL6 = "SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
        Set OHLoan6 = CurrentDb().OpenRecordset(SQL6, dbOpenDynaset, dbSeeChanges)

        If OHLoan6("fPaymentNotice") = True { //Fiona

        MsgBox "Please note: All the payment goes to Interest for this loan!"
        }

    }

    Private void OpenPage() {
        txtTotalAmount = cPaymentDue
        txtCurrentPrincipal = cPrincipalBalance //this is from the parent loa record
        TxtUnpaidIMP = cIMP
        txtUnpaidReturnedCheck = cUnpaidReturnedCheckFee
        txtUnpaidLateCharge = cUnpaidLateChargeFee //Unpaid Late Charge on Form set to runnning Total on Loan Table
        UnpaidReturnedCheckFeeHistory = cUnpaidReturnedCheckFee
        UnpaidLateChargeFeeHistory = cUnpaidLateChargeFee

        If nGracePeriodDays = "" Then GraceDays = "15" Else GraceDays = nGracePeriodDays
        If PaymentDate = "" Then Me.txtPaymentReceivedDate = Date Else Me.txtPaymentReceivedDate = PaymentDate

        'Paula think = should be used for next due date
        'If CombPaymentType = 1 And MortgageCode = 2 Or CombPaymentType = 1 And MortgageCode = 4 Or CombPaymentType = 1 And MortgageCode = 6 Then
        If CombPaymentType = 1 And sLateChargeType <> "NA" Then

        //Date on Form > Next date in DB
        If Me.txtPaymentReceivedDate >= Me.dNextDuePayment + GraceDays Then
        LblLateChargeFee.Visible = True
        cmdLateFeePayNow.Visible = True
        cmdLateFeePayNo.Visible = True
        LblLateChargeFee.Caption = "Past Due,  Apply Late Fee: $ " & Me.cLateChargeFee

        txtUnpaidLateChargeFee = 0 //Late Fee Remaining on Form
        BeforeUnpaidLateChargeFee = 0
        txtUnpaidLateCharge = txtUnpaidLateCharge + txtUnpaidLateChargeFee
        txtUnpaidLateChargeFee.FontBold = False
        txtUnpaidLateChargeFee.ForeColor = 0

        txtTotalAmount.Locked = True
        Else
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False
        txtTotalAmount.Locked = False

        Me.txtUnpaidLateChargeFee = 0
        txtUnpaidLateChargeFee.FontBold = False
        txtUnpaidLateChargeFee.ForeColor = 0
        End If
            End If

            If TxtUnpaidIMP = 0 Then TxtUnpaidIMP.FontBold = False Else TxtUnpaidIMP.FontBold = True
        If txtUnpaidReturnedCheck = 0 Then txtUnpaidReturnedCheck.FontBold = False Else txtUnpaidReturnedCheck.FontBold = True
        If txtUnpaidLateCharge = 0 Then txtUnpaidLateCharge.FontBold = False Else txtUnpaidLateCharge.FontBold = True

        LookUpPaymentMonth();

        Select Case MortgageCode
        Case 1, 3 //Interest Only
        Code1();
        Case 2 //Mortgage Monthly
        Code2();
        Case 4 //Mortgage Annually
        Code4();
        Case 6 //Mortgage Quarterly
        Code3();
        End Select

        Me.txtInterest = Round(LoanInterest, 2)
        Me.txtPrincipal = Round(LoanPrincipal, 2)
        Me.txtPaidToDate = PaidToDate
        Me.txtLateChargeFee = 0
        Me.txtReturnedCheckFee = 0
        Me.TxtIMP = 0
        Me.txtReconveyanceFee = 0
        Me.txtUnpaidReturnedCheckFee = 0
        Me.txtNetBalance = 0
        Me.txtPrincipalBalance = txtCurrentPrincipal - txtPrincipal

    }

    Private void Form_Unload(Integer Cancel) {
        //This is required in case user Closes Form with the Calendar still open. It also handles when the user closes the application with the Calendar still open.
        If Not mc Is Nothing Then
        If mc.IsCalendar Then
        Cancel = 1
        return;
        End If
        Set mc = Nothing
        End If
    }

    //When they click accept
    Private void btnApply_Click() {

    //pseudo code

    'If IsNull(txtTotalAmount) Or txtTotalAmount = 0 Then
    '    MsgBox "Please Enter a Valid Total Payment Amount.", vbExclamation, "OH Loan"
    '    Exit Sub
    'End If

    Stop



            If IsNull(txtPaidToDate) Then
            MsgBox "Please Enter a Valid Payment Due Date.", vbExclamation, "OH Loan"
            Exit Sub
            End If

            If IsNull(txtPaymentReceivedDate) Then txtPaymentReceivedDate = Date


        Date TransactionDate;
        Date PrintingDate;
        //TransactionDate = txtPaymentReceivedDate

        If TransactionDate < YearClosedDate Then
        MsgBox "Invalid Transaction Date because the Year has been closed. ", vbExclamation, "OH Loan"
        Exit Sub
        End If


        ## TO DO
        Select Case CombPaymentType
                Case 1
        AcceptingPayment
        Case 2
        AcceptingImpound
        Case 3
        AcceptingNSF
        Case 4
        AcceptingReturnCheck
        Case 5
        AcceptingPayment
        Case 6
        AcceptingPayoff
        Case 7
        AcceptingWriteoff
        End Select

        End Sub
    }

    private void LookUpPaymentMonth() {
        //get last payment
        Dim OHLoan2 As Recordset, SQL2 As String
            SQL2 = "SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " AND sType = 'Payment' ORDER BY qryLoanPayment.nMonth DESC"
    Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
            If OHLoan2.EOF = True Then
            nMonth = 0
            Else
    nMonth = OHLoan2("nMonth")
    LastPaymentDate = OHLoan2("dPaymentReceivedDate")
    OldInterestAccrual = OHLoan2("cInterestAccrual")
    End If

    }

    private void AcceptingPayment() {
        If Me.txtTotalAmount < cPaymentDue And CombPaymentType = 1 Then
        Dim strMsg As String
        strMsg = "The Received Payment is less then Scheduled Payment?"
        If MsgBox(strMsg, vbOKCancel + vbQuestion, "OH Loan") = vbOK Then
        Else
        Me.txtTotalAmount = Me.cPaymentDue
        Exit Sub
        End If
            End If

            LookUpPaymentMonth();
        PaymentAccept();
        EditLoan();
        EditLoanFundSources();

        Forms!frmLoan.Form.Recalc

        ActivityTracking
        DoCmd.Close
        Forms!frmLoan.Form.Requery
        Forms!frmLoan.fsubLoan_LoanPayment.Requery

    }

    private void PaymentAccept() {
        //Add New Payment Record to Database
        Dim OHloan As Recordset
            Set OHloan = CurrentDb().OpenRecordset("tblLoanPayment", dbOpenDynaset, dbSeeChanges)

    OHloan.AddNew
            OHloan("nLoanID") = Me.nLoanID
            OHloan("nMonth") = nMonth + 1
    OHloan("sType") = "Payment"
            If Me.txtUnpaidLateChargeFee > 0 Then
            OHloan("sNotice") = "*"
            Else
    OHloan("sNotice") = " "
    End If
        OHloan("sSubfund") = Me.sSubfund
    OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
    OHloan("cInterest") = Me.txtInterest
    OHloan("cPrincipal") = Me.txtPrincipal
    OHloan("dPaidToDate") = Me.txtPaidToDate
    OHloan("cLateChargeFee") = Me.txtLateChargeFee
    OHloan("cReturnedCheckFee") = Me.txtReturnedCheckFee
    OHloan("cIMP") = 0
    OHloan("cUnpaidReturnedCheckFee") = 0
    OHloan("cUnpaidLateChargeFee") = Me.txtUnpaidLateChargeFee //Late Fee Remaining
    OHloan("cPaymentReceived") = Me.txtTotalAmount
    OHloan("cReconveyanceFee") = Me.txtReconveyanceFee
    OHloan("sNotes") = Me.txtNotes
    OHloan("cUnpaidReturnedCheckFeeHistory") = UnpaidReturnedCheckFeeHistory
    OHloan("cUnpaidLateChargeFeeHistory") = UnpaidLateChargeFeeHistory

         Select Case MortgageCode
        Case 1, 3
        If CombPaymentType = 6 Or CombPaymentType = "7" Then
        OHloan("cInterestAccrual") = 0
        Else
        Code1();
        OHloan("cInterestAccrual") = NewLoanInterestAccrual
        End If
            Case 2, 4, 6
            OHloan("cInterestAccrual") = 0
            End Select

            OHloan("cPrincipalBalance") = LoanBalance - Me.txtPrincipal
            OHloan("sPaymentType") = Me.CombCashType
            OHloan("sAcceptedBy") = EmployeeName
            OHloan("dEnterDate") = Date
            OHloan. Update
                OHloan.Close
        Set OHloan = Nothing

    }

    private void EditLoan() {
        Dim OHLoan1 As Recordset, SQL1 As String
            SQL1 = "SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
    Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

    OHLoan1.Edit
            OHLoan1("cPrincipalBalance") = LoanBalance - Me.txtPrincipal
            OHLoan1("dLastPayment") = Me.txtPaidToDate

    Select Case MortgageCode
    Case 1, 4
    OHLoan1("dNextDuePayment") = DateAdd("yyyy", 1, Me.txtPaidToDate)
    Case 2, 3
    OHLoan1("dNextDuePayment") = DateAdd("m", 1, Me.txtPaidToDate)
    Case 6
    OHLoan1("dNextDuePayment") = DateAdd("q", 1, Me.txtPaidToDate)
    End Select

         OHLoan1("cTotalPayment") = OHLoan1("cTotalPayment") + txtTotalAmount
        OHLoan1("cTotalInterest") = OHLoan1("cTotalInterest") + Me.txtInterest
        OHLoan1("cUnpaidLateChargeFee") = txtUnpaidLateCharge
        OHLoan1("cUnpaidReturnedCheckFee") = txtUnpaidReturnedCheck
        OHLoan1("fLoanPayment") = True

        If CombPaymentType = "6" Or CombPaymentType = "7" Then
        OHLoan1("sLoanStatus") = "2"
        OHLoan1("dLoanCloseDate") = txtPaymentReceivedDate
        End If

            OHLoan1.Update
    }
    private void EditLoanFundSources() {
        Dim OHLoan4 As Recordset, SQL4 As String
            SQL4 = "SELECT tblLoanFundSources.* FROM tblLoanFundSources WHERE nLoanID = " & Me.nLoanID & ""
    Set OHLoan4 = CurrentDb().OpenRecordset(SQL4, dbOpenDynaset, dbSeeChanges)

        OHLoan4.Edit
                OHLoan4 ("cPrincipalBalance") = OHLoan4("cPrincipalBalance") - Me.txtPrincipal
        OHLoan4. Update

    }
    Private void AcceptingImpound() {
        Dim OHloan As Recordset
            Set OHloan = CurrentDb().OpenRecordset("tblLoanPayment", dbOpenDynaset, dbSeeChanges)

        OHloan.AddNew
                OHloan ("nLoanID") = Me.nLoanID
        OHloan("sType") = "Impound"
        OHloan("sSubfund") = Me.sSubfund
        OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
        OHloan("cPaymentReceived") = Me.txtTotalAmount
        OHloan("cIMP") = TxtIMP
        OHloan("cIMPBalance") = TxtUnpaidIMP + TxtIMP
        OHloan("cUnpaidReturnedCheckFeeHistory") = UnpaidReturnedCheckFeeHistory
        OHloan("cUnpaidLateChargeFeeHistory") = UnpaidLateChargeFeeHistory
        OHloan("sNotes") = Me.txtNotes
        OHloan("sPaymentType") = Me.CombCashType
        OHloan("sAcceptedBy") = EmployeeName
        OHloan("dEnterDate") = Date
        OHloan. Update

        EditAcceptingImpoundLoan();
        Forms!frmLoan.Form.Recalc

        sApplication = "Loan Payment Impound"
        LoanID = Me.nLoanID
        sTrackingAction = "Payment Date and Amount: " & PaidToDate & " and " & txtTotalAmount
        TrackingReport

    }
    Private void EditAcceptingImpoundLoan() {
        Dim OHLoan1 As Recordset, SQL1 As String
        SQL1 = " SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
        Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

        OHLoan1.Edit
        OHLoan1("cIMP") = TxtUnpaidIMP + TxtIMP
        OHLoan1. Update

    }

    Private void AcceptingNSF() {
        Dim OHloan As Recordset
                Set OHloan = CurrentDb() .OpenRecordset("tblLoanPayment", dbOpenDynaset, dbSeeChanges)

        OHloan.AddNew
        OHloan("nLoanID") = Me.nLoanID
        OHloan("sType") = " NSF Fee"
        OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
        OHloan("cPaymentReceived") = Me.txtTotalAmount
        OHloan("cUnpaidReturnedCheckFee") = txtUnpaidReturnedCheckFee
        OHloan("cUnpaidReturnedCheckFeeHistory") = UnpaidReturnedCheckFeeHistory
        OHloan("cUnpaidLateChargeFeeHistory") = UnpaidLateChargeFeeHistory
        OHloan("sNotes") = Me.txtNotes
        OHloan("sPaymentType") = Me.CombCashType
        OHloan("sAcceptedBy") = EmployeeName
        OHloan("dEnterDate") = Date
        OHloan. Update

                EditAcceptingNSFLoan();
        Forms! frmLoan.Form.Recalc

        sApplication = " Loan Payment NSF Fee"
        LoanID = Me.nLoanID
        sTrackingAction = " Payment Date and Amount: " & PaidToDate & " and " & txtTotalAmount
        TrackingReport

        DoCmd.Close
    }
    Private void EditAcceptingNSFLoan() {
        Dim OHLoan1 As Recordset, SQL1 As String
        SQL1 = " SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
        Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

        OHLoan1.Edit
        OHLoan1("cUnpaidReturnedCheckFee") = cUnpaidReturnedCheckFee + txtUnpaidReturnedCheckFee
        OHLoan1. Update

                OHLoan1. Close
    }
    Private void AcceptingReturnCheck() {

        LookUpPaymentMonth();
        ReturnCheckAccept();
        EditReturnCheckLoan();
        EditLoanFundSources();
        EditReturnCheckPayment();

        Forms!frmLoan.fsubLoan_LoanPayment.Requery
        Forms!frmLoan.Form.Recalc

        sApplication = "Loan Payment Return Check"
        LoanID = Me.nLoanID
        sTrackingAction = " Payment Date and Amount: " & PaidToDate & " and " & txtTotalAmount
        TrackingReport

        DoCmd.Close


    }
    Private void ReturnCheckAccept() {
    Dim OHloan As Recordset
            Set OHloan = CurrentDb() .OpenRecordset("tblLoanPayment", dbOpenDynaset, dbSeeChanges)

    OHloan.AddNew
            OHloan("nLoanID") = Me.nLoanID
            OHloan("nMonth") = nMonth + 1
    OHloan("sType") = " Payment"
            If Me.txtUnpaidLateChargeFee < 0 Then
            OHloan("sNotice") = "**"
            Else
    OHloan("sNotice") = " "
    End If
    OHloan("sSubfund") = Me.sSubfund
            OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
            OHloan("cInterest") = Me.txtInterest
            OHloan("cPrincipal") = Me.txtPrincipal
            OHloan("dPaidToDate") = Me.txtPaidToDate
            OHloan("cLateChargeFee") = Me.txtLateChargeFee
            OHloan("cReturnedCheckFee") = Me.txtReturnedCheckFee
            OHloan("cIMP") = 0
    OHloan("cUnpaidLateChargeFee") = Me.txtUnpaidLateChargeFee
            OHloan("cUnpaidReturnedCheckFee") = txtUnpaidReturnedCheckFee
            OHloan("cPaymentReceived") = Me.txtTotalAmount
            OHloan("cReconveyanceFee") = Me.txtReconveyanceFee
            OHloan("cUnpaidReturnedCheckFeeHistory") = UnpaidReturnedCheckFeeHistory
            OHloan("cUnpaidLateChargeFeeHistory") = UnpaidLateChargeFeeHistory
            OHloan("sNotes") = Me.txtNotes

            Select Case MortgageCode
    Case 1, 3
    Code1
            OHloan("cInterestAccrual") = NewLoanInterestAccrual
            Case 2, 4, 6
    OHloan("cInterestAccrual") = 0
    End Select

    OHloan("cPrincipalBalance") = LoanBalance - Me.txtPrincipal
            OHloan("sPaymentType") = Me.CombCashType
            OHloan("fReturnCheck") = True
    OHloan("sAcceptedBy") = EmployeeName
            OHloan("dEnterDate") = Date
            OHloan. Update
            OHloan. Close
            Set OHloan = Nothing

}
    Private void EditReturnCheckLoan()
    Dim OHLoan1 As Recordset, SQL1 As String
            SQL1 = "SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
    Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

    OHLoan1.Edit
            OHLoan1("cPrincipalBalance") = LoanBalance - Me.txtPrincipal
            OHLoan1("dLastPayment") = txtPaymentReceivedDate
            '        OHLoan1("dNextDuePayment") = Me.txtPaidToDate
    OHLoan1("dNextDuePayment") = PaidToDate
            OHLoan1("cTotalPayment") = OHLoan1("cTotalPayment") + txtTotalAmount
            OHLoan1("cTotalInterest") = OHLoan1("cTotalInterest") + Me.txtInterest
            OHLoan1("cUnpaidLateChargeFee") = txtUnpaidLateCharge
            OHLoan1("cUnpaidReturnedCheckFee") = txtUnpaidReturnedCheck
            OHLoan1.Update

}
    Private void EditReturnCheckPayment() {
    Dim OHLoan5 As Recordset, SQL1 As String
            SQL1 = "SELECT tblLoanPayment.* FROM tblLoanPayment WHERE nLoanPaymentID = " & LoanPaymentID & ""
    Set OHLoan5 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

    OHLoan5.Edit
            OHLoan5("fReturnCheck") = True
    OHLoan5.Update

    }
    Private void AcceptingPayoff() {
If Me.txtPrincipal <> txtCurrentPrincipal And CombPaymentType = 6 Or Me.txtPrincipal <> txtCurrentPrincipal And CombPaymentType = 7 Then
Dim strMsg As String
strMsg = "The Received Payoff Amount is not same as Principal Balance?"
If MsgBox(strMsg, vbOKCancel + vbQuestion, "OH Loan") = vbOK Then
Else
Exit Sub
End If
End If

LookUpPaymentMonth();
PaymentAccept();
EditLoan();
EditLoanFundSources();

Forms!frmLoan.Form.Recalc
Forms!frmLoan.fsubLoan_LoanPayment.Requery

ActivityTracking
DoCmd.Close
Forms!frmLoan.Form.Requery

}
    Private void AcceptingWriteoff() {
        If Me.txtPrincipal <> txtCurrentPrincipal And CombPaymentType = 6 Or Me.txtPrincipal <> txtCurrentPrincipal And CombPaymentType = 7 Then
        Dim strMsg As String
        strMsg = "The Received Payoff Amount is not same as Principal Balance?"
        If MsgBox(strMsg, vbOKCancel + vbQuestion, "OH Loan") = vbOK Then
        Else
        Exit Sub
        End If
            End If

            LookUpPaymentMonth();
        PaymentAccept();
        EditLoan();
        EditLoanFundSources();

        Forms!frmLoan.Form.Recalc
        Forms!frmLoan.fsubLoan_LoanPayment.Requery

        ActivityTracking
        DoCmd.Close
        Forms!frmLoan.Form.Requery

    }
    Private void cmdLateFeePayNo_Click() {
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False

        txtTotalAmount.Locked = False
    }
    Private void cmdLateFeePayNow_Click() {
        Select Case CombPaymentType
                Case 1
        txtUnpaidLateChargeFee = cLateChargeFee
        BeforeUnpaidLateChargeFee = cLateChargeFee
        txtUnpaidLateCharge = txtUnpaidLateCharge + txtUnpaidLateChargeFee
        txtUnpaidLateChargeFee.FontBold = True
        txtUnpaidLateChargeFee.ForeColor = 255
        Case 6, 7
        txtLateChargeFee = txtLateChargeFee + cLateChargeFee
        txtTotalAmount = txtInterest + txtPrincipal + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
        End Select

        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False

        txtTotalAmount.Locked = False
    }

    Private void CombPaymentType_AfterUpdate() {
        Select Case CombPaymentType
                Case 1
        Payment
        Me.CombCashType = "Cash"
        LblLateChargeFee.Visible = True
        cmdLateFeePayNow.Visible = True
        cmdLateFeePayNo.Visible = True
        LblPaymentTypeMessage.Visible = False
        Case 2
        Impound
        Me.CombCashType = "Cash"
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False
        txtTotalAmount.Locked = False
        LblPaymentTypeMessage.Visible = False
        Case 3
        NSF
        Me.CombCashType = "Cash"
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False
        txtTotalAmount.Locked = False
        LblPaymentTypeMessage.Visible = False
        Case 4
        ReturnCheck
        Me.CombCashType = "Cash"
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False
        txtTotalAmount.Locked = False
        LblPaymentTypeMessage.Visible = True
        LblPaymentTypeMessage.Caption = "Only Last Check can be Returned !"
        Case 5
        Curtailment
        Me.CombCashType = "Non Cash"
        LblLateChargeFee.Visible = False
        cmdLateFeePayNow.Visible = False
        cmdLateFeePayNo.Visible = False
        txtTotalAmount.Locked = False
        LblPaymentTypeMessage.Visible = False
        Case 6
        PayOff
        Me.CombCashType = "Cash"
        LblLateChargeFee.Visible = True
        cmdLateFeePayNow.Visible = True
        cmdLateFeePayNo.Visible = True
        LblPaymentTypeMessage.Visible = False
        Select Case MortgageCode
        Case 1, 3
        PayoffLookUpPaymentMonth
        PayoffCode1
        Case 2, 4, 6
        LookUpMonthLateFee

        LastPaymentDate = dLastPayment
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        PayoffCode2
        End Select
        Case 7
        WriteOff
        Me.CombCashType = "Non Cash"
        LblLateChargeFee.Visible = True
        cmdLateFeePayNow.Visible = True
        cmdLateFeePayNo.Visible = True
        LblPaymentTypeMessage.Visible = False
        Select Case MortgageCode
        Case 1, 3
        PayoffLookUpPaymentMonth
        PayoffCode1
        Case 2, 4, 6
        LookUpMonthLateFee

        LastPaymentDate = dLastPayment
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        PayoffCode2
        End Select

        End Select

    }


    Private void Code1() {

PaymentDue = Me.cPaymentDue
PaidToDate = Me.dNextDuePayment
InterestRate = Me.nInterestRate / nLoanDaysInYear / 100
LoanBalance = Me.cPrincipalBalance
'txtPaidToDate = txtPaymentReceivedDate

If nMonth = 0 {

        CheckInterestAccrual

        If LoanInterestAccrual > txtTotalAmount Then
        LoanInterest = txtTotalAmount
        LoanPrincipal = 0
        NewLoanInterestAccrual = LoanInterestAccrual - txtTotalAmount
        Else
        LoanInterest = LoanInterestAccrual
        LoanPrincipal = txtTotalAmount - LoanInterestAccrual
        NewLoanInterestAccrual = LoanInterestAccrual - Me.txtInterest
        End If
        }
Else {
        LoanInterestAccrual = Round(LoanBalance * InterestRate * (Me.txtPaymentReceivedDate - LastPaymentDate), 2) + OldInterestAccrual
        If LoanInterestAccrual > txtTotalAmount Then
        LoanInterest = txtTotalAmount
        LoanPrincipal = 0
        NewLoanInterestAccrual = LoanInterestAccrual - txtTotalAmount
        Else
        LoanInterest = LoanInterestAccrual
        LoanPrincipal = txtTotalAmount - LoanInterestAccrual
        NewLoanInterestAccrual = LoanInterestAccrual - Me.txtInterest
        End If
            End If

    }
    Private void Code2() {
        PaymentDue = Me.cPaymentDue
        PaidToDate = Me.dNextDuePayment
        InterestRate = Format((nInterestRate / 1200), "##0.0000")
        LoanBalance = Round(cPrincipalBalance, 2)
        Me.txtPaidToDate = PaidToDate
        LoanInterest = Format(LoanBalance * nInterestRate / 1200, "##0.00")
        LoanPrincipal = txtTotalAmount - LoanInterest
    }
    Private void Code3() {
        PaymentDue = Me.cPaymentDue
        PaidToDate = Me.dNextDuePayment
        InterestRate = Format((nInterestRate / 300), "##0.0000")
        LoanBalance = Round(cPrincipalBalance, 2)
        Me.txtPaidToDate = PaidToDate
        LoanInterest = Format(LoanBalance * nInterestRate / 300, "##0.00")
        LoanPrincipal = txtTotalAmount - LoanInterest
    }
    Private void Code4() {
        PaymentDue = Me.cPaymentDue
        PaidToDate = Me.dNextDuePayment
        InterestRate = Me.nInterestRate / 100
        LoanBalance = Me.cPrincipalBalance
        Me.txtPaidToDate = PaidToDate

        LoanInterest = Round(LoanBalance * InterestRate, 2)
        LoanPrincipal = txtTotalAmount - LoanInterest
    }
    Private void CheckInterestAccrual() {
        Dim OHloan3 As Recordset, SQL3 As String, PaymentReceivedDate As Date, PaymentReceived As Currency
        SQL3 = " SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & ""
        Set OHloan3 = CurrentDb().OpenRecordset(SQL3, dbOpenDynaset, dbSeeChanges)

        LoanInterestAccrual = 0
        Do Until OHloan3. EOF
                PaymentReceived = OHloan3 !cPaymentReceived
        PaymentReceivedDate = OHloan3!dPaymentReceivedDate
        LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * (Me.txtPaymentReceivedDate - PaymentReceivedDate), 2)
        OHloan3.MoveNext
        Loop

        OHloan3.Close
        Set OHloan3 = Nothing
    }
    Private void btnClose_Click() {
        DoCmd.Close
    }
    Private void ActivityTracking() {
        sApplication = "Loan Payment"
        LoanID = Me.nLoanID
        If CombPaymentType = "6" Then
        sTrackingAction = "Paid Off"
        Else
        '        sTrackingAction = "Payment Date and Amount: " & PaidToDate & " and " & txtTotalAmount
        '        Changed code using txtPaymentReceivedDate to replace PaidToDate 6/23/2011

        sTrackingAction = "Payment Date and Amount: " & txtPaymentReceivedDate & " and " & txtTotalAmount
        End If
            TrackingReport
    }

    Private void txtInterest_AfterUpdate() {
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        End Sub
        Private Sub txtLateChargeFee_AfterUpdate()
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal

        If txtUnpaidLateCharge <> 0 Then txtUnpaidLateCharge = BeforeLateChargeFee - txtLateChargeFee
        If txtUnpaidLateChargeFee <> 0 Then txtUnpaidLateChargeFee = BeforeUnpaidLateChargeFee - txtLateChargeFee
    }
    Private void txtLateChargeFee_GotFocus() {
        BeforeLateChargeFee = txtUnpaidLateCharge + txtLateChargeFee
    }
    Private void txtPaidToDate_AfterUpdate() {

        Dim MyYear As String, MyMonth As String, MyDay As String, NewDate As String
        If txtPaidToDate < dLoanStart Then
        MyYear = year(txtPaidToDate)
        MyMonth = Month(txtPaidToDate)
        MyDay = day(txtPaymentReceivedDate)
        NewDate = MyMonth & "/" & MyDay & "/" & "20" & Right(MyYear, 2)
        txtPaidToDate = CDate(NewDate)
        End If

    }

    Private void txtPaymentReceivedDate_AfterUpdate() {
        Select Case CombPaymentType
                Case 1
        PaymentDate = Me.txtPaymentReceivedDate
        OpenPage
        Me.txtTotalAmount.SetFocus
        Case 2, 3, 4, 5
        Case 6, 7
        Select Case MortgageCode
        Case 1, 3
        PayoffLookUpPaymentMonth
        PayoffCode1
        Case 2, 4, 6
        LastPaymentDate = dLastPayment
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        PayoffCode2
        End Select
        End Select

    }

    Private void txtPaymentReceivedDate_DblClick(Integer Cancel) {
        Select Case CombPaymentType
                Case 1
        Dim blRet As Boolean
        Dim dtStart As Date, dtEnd As Date

        dtStart = Nz(Me.txtPaymentReceivedDate. Value, 0)
        dtEnd = 0

        Me.txtPaymentReceivedDate = dtStart
        PaymentDate = dtStart

        OpenPage
        Me.txtTotalAmount.SetFocus
        Case 2, 3, 4, 5
        Case 6, 7
        Select Case MortgageCode
        Case 1, 3
        PayoffLookUpPaymentMonth();
        PayoffCode1();
        Case 2, 4, 6
        LastPaymentDate = dLastPayment
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        PayoffCode2();
        End Select
        Me.txtTotalAmount.SetFocus
        End Select
    }

    Private void txtPrincipal_AfterUpdate() {
        txtInterest = txtTotalAmount - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
    }
    Private void txtReconveyanceFee_AfterUpdate() {
        Select Case CombPaymentType
                Case 1, 2, 3, 4, 5
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        Case 6, 7
        txtInterest = txtTotalAmount - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee - TxtIMP
        End Select

    }
    Private void txtReturnedCheckFee_AfterUpdate() {
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        txtUnpaidReturnedCheck = BeforeReturnedCheckFee - txtReturnedCheckFee
    }
    Private void txtReturnedCheckFee_GotFocus() {
        BeforeReturnedCheckFee = txtUnpaidReturnedCheck + txtReturnedCheckFee
    }
    Private void txtTotalAmount_AfterUpdate() {

        Select Case CombPaymentType
                Case 1
        Select Case MortgageCode
        Case 1, 3
        Code1
        Me.txtInterest = LoanInterest
        Me.txtPrincipal = LoanPrincipal

        Case 2, 4, 6
        If CombPaymentType = 1 Then CheckPaymentDiff();
        End Select

        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        Case 2
        TxtIMP = txtTotalAmount
        Case 3
        txtUnpaidReturnedCheckFee = txtTotalAmount
        Case 5
        txtInterest = 0
        txtPrincipal = txtTotalAmount
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        Case 6, 7
        txtInterest = txtTotalAmount - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee - TxtIMP

        End Select

        txtTotalAmount.Locked = True
    }
    Private void CheckPaymentDiff() {
        Integer DiffKey;
        Currency PaymentDiff;
        Currency ChargeRemaining;
        PaymentDiff = txtTotalAmount - txtInterest - LoanPrincipal

        If PaymentDiff < 0 Then DiffKey = 3
        If PaymentDiff > 0 Then
        If txtUnpaidReturnedCheck > 0 Then
        If PaymentDiff > (txtUnpaidReturnedCheck) Then
        If PaymentDiff > (txtUnpaidReturnedCheck + txtUnpaidLateCharge) Then
        DiffKey = 21
        Else
        DiffKey = 22
        End If Else
                DiffKey = 23
                End If Else
                If txtUnpaidLateCharge > 0 Then
                DiffKey = 24
                Else
                txtPrincipal = txtTotalAmount - txtInterest
                End If
            End If
            End If

            Select Case DiffKey
                Case 21
        txtReturnedCheckFee = txtUnpaidReturnedCheck
        txtLateChargeFee = txtUnpaidLateCharge
        txtUnpaidReturnedCheck = 0
        txtUnpaidLateCharge = 0
        txtUnpaidLateChargeFee = 0
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee - txtReturnedCheckFee

        Case 22
        If PaymentDiff - txtUnpaidReturnedCheck - txtUnpaidLateCharge = 0 Then
        txtReturnedCheckFee = txtUnpaidReturnedCheck
        txtLateChargeFee = txtUnpaidLateCharge
        txtUnpaidReturnedCheck = 0
        txtUnpaidLateCharge = 0
        txtUnpaidLateChargeFee = 0
        Else
        txtReturnedCheckFee = txtUnpaidReturnedCheck
        txtLateChargeFee = PaymentDiff - txtReturnedCheckFee
        txtUnpaidReturnedCheck = 0
        txtUnpaidLateCharge = txtUnpaidLateCharge - txtLateChargeFee
        If txtLateChargeFee >= txtUnpaidLateChargeFee Then
        txtUnpaidLateChargeFee = 0
        Else
        txtUnpaidLateChargeFee = txtUnpaidLateChargeFee - txtLateChargeFee
        End If
            End If

            Case 23
        If PaymentDiff - txtUnpaidReturnedCheck = 0 Then
        txtReturnedCheckFee = txtUnpaidReturnedCheck
        txtUnpaidReturnedCheck = 0
        Else
        txtReturnedCheckFee = PaymentDiff
        txtUnpaidReturnedCheck = txtUnpaidReturnedCheck - txtReturnedCheckFee
        End If

            Case 24
        If PaymentDiff - txtUnpaidLateCharge >= 0 Then
        txtLateChargeFee = txtUnpaidLateCharge
        txtPrincipal = txtTotalAmount - txtInterest - txtLateChargeFee
        txtUnpaidLateChargeFee = 0
        txtUnpaidLateCharge = 0
        Else
        If PaymentDiff - txtUnpaidLateChargeFee >= 0 Then
        txtLateChargeFee = PaymentDiff
        txtUnpaidLateChargeFee = 0
        txtUnpaidLateCharge = txtUnpaidLateCharge - txtLateChargeFee
        Else
        txtLateChargeFee = PaymentDiff
        txtUnpaidLateChargeFee = txtUnpaidLateChargeFee - txtLateChargeFee
        txtUnpaidLateCharge = txtUnpaidLateCharge - txtLateChargeFee
        End If
            End If

            Case 3
        If txtTotalAmount >= LoanInterest Then
        txtPrincipal = txtTotalAmount - LoanInterest
        Else
        txtPrincipal = 0
        txtInterest = txtTotalAmount
        MsgBox "Payment Amount is not enough for Loan Interest.", vbExclamation, "OH Loan"
        Exit Sub
        End If
            End Select

        txtNetBalance = txtTotalAmount - txtInterest - txtPrincipal - txtLateChargeFee - txtReturnedCheckFee - txtReconveyanceFee
        If txtNetBalance = 0 Then txtNetBalance.ForeColor = 8388608 Else txtNetBalance.ForeColor = 255

    }
    Private void Impound() {
        txtTotalAmount = 0
        txtInterest.Visible = False
        txtPrincipal.Visible = False
        txtPaidToDate.Visible = False
        txtLateChargeFee.Visible = False
        txtReturnedCheckFee.Visible = False
        txtReconveyanceFee.Visible = False
        txtUnpaidReturnedCheckFee.Visible = False
        txtUnpaidLateChargeFee.Visible = False
        txtNetBalance.Visible = False
        TxtIMP.Visible = True
        txtNotes.Visible = True
        txtNotes = "Impound"
    }
    Private void NSF() {
        txtTotalAmount = cReturnedCheckFee
        txtInterest.Visible = False
        txtPrincipal.Visible = False
        txtPaidToDate.Visible = False
        txtLateChargeFee.Visible = False
        txtReturnedCheckFee.Visible = False
        txtReconveyanceFee.Visible = False
        txtUnpaidReturnedCheckFee.Visible = True
        txtNotes.Visible = True
        txtNotes = " Return Check"
        txtUnpaidReturnedCheckFee = cReturnedCheckFee
        txtUnpaidLateChargeFee.Visible = False
        txtNetBalance.Visible = False
        TxtIMP.Visible = False
    }

    Private void ReturnCheck() {

        Dim OHLoan2 As Recordset, SQL2 As String
        SQL2 = " SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " AND sType = 'Payment' AND fReturnCheck = False ORDER BY tblLoanPayment.nMonth DESC "
        Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
        If OHLoan2.EOF = True Then
        MsgBox "No Payment has been made for this loan.", vbExclamation, "OH Loan"
        Exit Sub
        Else
        LoanPaymentID = OHLoan2("nLoanPaymentID")
        txtPaymentReceivedDate = OHLoan2("dPaymentReceivedDate")
        txtInterest = OHLoan2("cInterest") * -1
        txtPrincipal = OHLoan2("cPrincipal") * -1
        PaidToDate = OHLoan2("dPaidToDate")
        //       LookUpLastPaidToDate
        txtPaidToDate = OHLoan2("dPaidToDate")
        //        txtPaidToDate = LastPaymentDate
        txtLateChargeFee = OHLoan2("cLateChargeFee") * -1
        txtReturnedCheckFee = OHLoan2("cReturnedCheckFee") * -1
        TxtIMP = OHLoan2("cIMP") * -1
        txtReconveyanceFee = OHLoan2("cReconveyanceFee") * -1
        txtNotes = " Return Check"
        txtTotalAmount = OHLoan2("cPaymentReceived") * -1
        txtUnpaidLateChargeFee = OHLoan2("cUnpaidLateChargeFee") * -1
        txtUnpaidReturnedCheckFee = cReturnedCheckFee
        End If
        OHLoan2.Close
        Set OHLoan2 = Nothing

        txtInterest.Visible = True
        txtPrincipal.Visible = True
        txtPaidToDate.Visible = True
        txtLateChargeFee.Visible = True
        txtReturnedCheckFee.Visible = True
        txtReconveyanceFee.Visible = True
        txtUnpaidReturnedCheckFee.Visible = True
        txtUnpaidLateChargeFee.Visible = True
        txtNetBalance.Visible = True
        TxtIMP.Visible = False
        txtNotes.Visible = True
        txtUnpaidReturnedCheck = cUnpaidReturnedCheckFee - txtReturnedCheckFee + txtUnpaidReturnedCheckFee
        txtUnpaidLateCharge = cUnpaidLateChargeFee - txtLateChargeFee + txtUnpaidLateChargeFee
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
        txtInterest.Locked = True
        txtPrincipal.Locked = True
        txtLateChargeFee.Locked = True
        txtReturnedCheckFee.Locked = True
        txtReconveyanceFee.Locked = True
        txtUnpaidLateChargeFee.Locked = True
        txtTotalAmount.Locked = True
        '    txtTotalAmount.Locked = False

    }
    Private void Curtailment() {
        txtTotalAmount = 0
        txtInterest = 0
        txtPrincipal = 0
        txtPaidToDate = dLastPayment
        txtLateChargeFee.Visible = False
        txtReturnedCheckFee.Visible = False
        txtReconveyanceFee.Visible = False
        txtUnpaidReturnedCheckFee.Visible = False
        txtUnpaidLateChargeFee.Visible = False
        txtNetBalance.Visible = False
        TxtIMP.Visible = False
        txtNotes.Visible = True
        txtNotes = "Curtailment"
        txtPrincipalBalance = cPrincipalBalance - txtPrincipal
    }
    Private void PayOff() {
        txtInterest.Visible = True
        txtPrincipal.Visible = True
        txtPrincipal = cPrincipalBalance
        txtPaidToDate.Visible = True
        txtLateChargeFee.Visible = True
        txtLateChargeFee = cUnpaidLateChargeFee
        txtReturnedCheckFee.Visible = True
        txtReturnedCheckFee = cUnpaidReturnedCheckFee
        txtReconveyanceFee.Visible = True
        txtReconveyanceFee = cReconveyanceFee
        txtUnpaidReturnedCheckFee.Visible = False
        txtUnpaidLateChargeFee.Visible = False
        txtNetBalance.Visible = False
        TxtIMP.Visible = True
        TxtIMP = cIMP
        txtNotes.Visible = True
        txtNotes = "Payoff By Customer"
        txtTotalAmount = txtPrincipal + txtInterest + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
        Me.txtPrincipalBalance = txtCurrentPrincipal - txtPrincipal
    }
    Private void WriteOff() {
        txtInterest.Visible = True
        txtPrincipal.Visible = True
        txtPrincipal = cPrincipalBalance
        txtPaidToDate.Visible = True
        txtLateChargeFee.Visible = True
        txtLateChargeFee = cUnpaidLateChargeFee
        txtReturnedCheckFee.Visible = True
        txtReturnedCheckFee = cUnpaidReturnedCheckFee
        txtReconveyanceFee.Visible = True
        txtReconveyanceFee = cReconveyanceFee
        txtUnpaidReturnedCheckFee.Visible = False
        txtUnpaidLateChargeFee.Visible = False
        txtNetBalance.Visible = False
        TxtIMP.Visible = True
        TxtIMP = cIMP
        txtNotes.Visible = True
        txtNotes = "Write Off By OH"
        txtTotalAmount = txtPrincipal + txtInterest + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
        Me.txtPrincipalBalance = txtCurrentPrincipal - txtPrincipal
    }

    Private void txtTotalAmount_Click() {
        txtTotalAmount.Locked = False
    }

    Private void txtUnpaidLateChargeFee_AfterUpdate() {
        txtUnpaidLateCharge = txtUnpaidLateCharge - (cLateChargeFee - txtUnpaidLateChargeFee)
        txtUnpaidLateChargeFee.Locked = True
    }
    Private void txtUnpaidReturnedCheckFee_AfterUpdate() {
        txtUnpaidReturnedCheck = cUnpaidReturnedCheckFee - txtReturnedCheckFee + txtUnpaidReturnedCheckFee
    }
    Private void PayoffLookUpPaymentMonth() {
        Dim OHLoan2 As Recordset, SQL2 As String
        SQL2 = " SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " ORDER BY nMonth DESC "
        Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
        If OHLoan2.EOF = True Then
        nMonth = 0
        Else
        nMonth = OHLoan2("nMonth")
        LastPaymentDate = OHLoan2("dPaymentReceivedDate")
        InterestAccrual = OHLoan2("cInterestAccrual")
        Days = Round((Me.txtPaymentReceivedDate - LastPaymentDate) * nLoanDaysInYear / 365, 0)
        End If
            OHLoan2.Close
                    Set OHLoan2 = Nothing
    }
    Private void PayoffCode1() {

        If nMonth = 0 Then
        PayoffCheckInterestAccrual

        txtInterest = LoanInterestAccrual
        txtTotalAmount = txtPrincipal + txtInterest + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
        Else

        LoanInterest = Format(cPrincipalBalance * nInterestRate / (nLoanDaysInYear * 100), "##0.0000")

        txtInterest = InterestAccrual + Round(LoanInterest * Days, 2)
        txtTotalAmount = txtPrincipal + txtInterest + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
        End If

    }
    Private void PayoffCode2() {
        LoanInterest = Format(cPrincipalBalance * nInterestRate / (nLoanDaysInYear * 100), "##0.0000")
        txtInterest = Round(LoanInterest * Days, 2)
        txtTotalAmount = txtPrincipal + txtInterest + txtLateChargeFee + txtReturnedCheckFee + txtReconveyanceFee + TxtIMP
    }
    Private void PayoffCheckInterestAccrual() {
        Dim OHloan3 As Recordset, SQL3 As String, PaymentReceivedDate As Date, PaymentReceived As Currency
        SQL3 = " SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & " ORDER BY dPaymentReceivedDate"
        Set OHloan3 = CurrentDb().OpenRecordset(SQL3, dbOpenDynaset, dbSeeChanges)

        If OHloan3.EOF Then
        PaymentReceived = 0
        PaymentReceivedDate = Date
        LoanInterestAccrual = 0
        Else
        LoanInterestAccrual = 0
        OHloan3.MoveFirst

        Do Until OHloan3. EOF
                PaymentReceived = OHloan3 !cPaymentReceived
        PaymentReceivedDate = OHloan3!dPaymentReceivedDate
        LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * (Me.txtPaymentReceivedDate - PaymentReceivedDate) * nLoanDaysInYear / 365, 2)
        OHloan3.MoveNext
        Loop
        End If

            OHloan3.Close
                    Set OHloan3 = Nothing
    }
    Private void LookUpLastPaidToDate() {

        Dim OHLoan2 As Recordset, SQL2 As String, iCounter As Integer, RecordCheck As Byte
        SQL2 = " SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " AND sType = 'Payment' AND fReturnCheck = False ORDER BY tblLoanPayment.nMonth DESC "
        Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
        If OHLoan2.EOF = True Then
        MsgBox "No Payment has been made for this loan.", vbExclamation, "OH Loan"
        Exit Sub
        Else
        RecordCheck = True
        iCounter = 0
        Do Until RecordCheck = False
        LastPaymentDate = OHLoan2("dPaidToDate")
        iCounter = iCounter + 1
        If iCounter = 2 Then
        RecordCheck = False
        Exit Do
        End If
            OHLoan2.MoveNext
                    Loop
        End If
            OHLoan2.Close
                    Set OHLoan2 = Nothing
    }
    Private void LookUpMonthLateFee() {
        Dim MonthLateFee As Integer
                Select Case MortgageCode
        Case 2
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + nGracePeriodDays) Then
        MonthLateFee = DateDiff("m", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("m", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            Case 4
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + nGracePeriodDays) Then
        MonthLateFee = DateDiff("yyyy", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("yyyy", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            Case 6
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + nGracePeriodDays) Then
        MonthLateFee = DateDiff("q", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("q", (Me.dLastPayment + nGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            End Select

        If MonthLateFee > 0 Then
        Me.txtLateChargeFee. Value = txtUnpaidLateCharge. Value + txtUnpaidReturnedCheck. Value + MonthLateFee * Me.cLateChargeFee. Value
        Else
        Me.txtLateChargeFee. Value = txtUnpaidLateCharge. Value + txtUnpaidReturnedCheck. Value
        End If

    }




}