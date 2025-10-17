/**
 * Created by peter on 10/16/2025.
 */

public with sharing class LoanPayoffServiceMF {

    Option Compare Database
            Option Explicit
            ' This declares the MonthCalendar Class
    Private mc As clsMonthCal

    Private Subfund As String, SubfundInterest As Currency, SubfundPrincipal As Currency, SubfundPayOffAmount As Currency
    Private InterestRate As Double, LoanInterestAccrual As Currency, PrincipalTotals As Currency, LastPaymentDate As Date
    Private PrepaymentGracePeriodDays As Integer
    Private Sub btnPrint_Click()

    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryPayOffDelete")
    DoCmd.SetWarnings True


    Dim OHloan As Recordset
            Set OHloan = CurrentDb().OpenRecordset("tblLoanPayOff", dbOpenDynaset, dbSeeChanges)

    OHloan.AddNew
            OHloan("nLoanID") = Me.nLoanID
            OHloan("sLoanID") = Me.sLoanID
            OHloan("sProjectName") = Me.sProjectName
            OHloan("sName") = Me.txtName
            OHloan("sLocation") = TextAddress
            OHloan("sLoanType") = Me.sLoanType
            OHloan("cLoanAmount") = Me.cLoanAmount
            OHloan("dLoanStart") = Me.dLoanStart
            OHloan("dLoanEnd") = Me.dLoanEnd
            OHloan("dLastPayment") = LastPaymentDate
            OHloan("cPaymentDue") = Me.cPaymentDue

            OHloan("cLateChargeFee") = Me.cLateChargeFee
            OHloan("cReturnedCheckFee") = Me.cReturnedCheckFee
            OHloan("cTotalChargeBalance") = Me.cTotalChargeBalance

            OHloan("cTotalPayment") = Me.cTotalPayment
            OHloan("cTotalInterest") = Me.cTotalInterest
            OHloan("cPrincipalBalance") = Me.cPrincipalBalance
            OHloan("nPaymentNumber") = Date
            OHloan("InterestRate") = Me.Rate
            OHloan("nPrepaymentGracePeriodDays") = Me.nPrepaymentGracePeriodDays
            OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
            OHloan("cTotalAmount") = Me.txtTotalAmount
            OHloan("sDaysOfInterest") = Me.txtDaysOfInterest
            OHloan("cInterest") = Me.txtInterest
            OHloan("cUnpaidInterest") = Me.txtUnpaidInterest
            OHloan("cPrincipal") = Me.txtPrincipal
            OHloan("cReconveyanceFee") = Me.txtReconveyanceFee
            OHloan("cTotalChargeFee") = Me.cTotalChargeBalance
            OHloan("cPerDiem") = Me.txtPerDiem

            OHloan.Update
            OHloan.Close
            Set OHloan = Nothing

            DoCmd.Close

            DoCmd.OpenReport "rpt4LoanPayOffMF", acViewPreview

            End Sub

    Private Sub btnSFPrint_Click()
    DoCmd.SetWarnings False
    DoCmd.OpenQuery ("qryPayOffDelete")
    DoCmd.SetWarnings True


    Dim OHloan As Recordset
            Set OHloan = CurrentDb().OpenRecordset("tblLoanPayOff", dbOpenDynaset, dbSeeChanges)

    OHloan.AddNew
            OHloan("nLoanID") = Me.nLoanID
            OHloan("sLoanID") = Me.sLoanID
            OHloan("sProjectName") = Me.sProjectName
            OHloan("sName") = Me.txtName
            OHloan("sLocation") = TextAddress
            OHloan("sLoanType") = Me.sLoanType
            OHloan("cLoanAmount") = Me.cLoanAmount
            OHloan("dLoanStart") = Me.dLoanStart
            OHloan("dLoanEnd") = Me.dLoanEnd
            OHloan("dLastPayment") = LastPaymentDate
            OHloan("cPaymentDue") = Me.cPaymentDue

            OHloan("cLateChargeFee") = Me.cLateChargeFee
            OHloan("cReturnedCheckFee") = Me.cReturnedCheckFee
            OHloan("cTotalChargeBalance") = Me.cTotalChargeBalance

            OHloan("cTotalPayment") = Me.cTotalPayment
            OHloan("cTotalInterest") = Me.cTotalInterest
            OHloan("cPrincipalBalance") = Me.cPrincipalBalance
            OHloan("nPaymentNumber") = Date
            OHloan("InterestRate") = Me.Rate
            OHloan("nPrepaymentGracePeriodDays") = Me.nPrepaymentGracePeriodDays
            OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
            OHloan("cTotalAmount") = Me.txtTotalAmount
            OHloan("sDaysOfInterest") = Me.txtDaysOfInterest
            OHloan("cInterest") = Me.txtInterest
            OHloan("cUnpaidInterest") = Me.txtUnpaidInterest
            OHloan("cPrincipal") = Me.txtPrincipal
            OHloan("cReconveyanceFee") = Me.txtReconveyanceFee
            OHloan("cTotalChargeFee") = Me.cTotalChargeBalance
            OHloan("cPerDiem") = Me.txtPerDiem

            OHloan.Update
            OHloan.Close
            Set OHloan = Nothing

            DoCmd.Close

            DoCmd.OpenReport "rpt4LoanPayOff_MF", acViewPreview
            End Sub

    Private Sub Form_Current()
    Me.Recalc
            End Sub
    Private Sub Form_Open(Cancel As Integer)

    If nPrepaymentGracePeriodDays = "" Then PrepaymentGracePeriodDays = "0" Else PrepaymentGracePeriodDays = nPrepaymentGracePeriodDays
            Me.txtPaymentReceivedDate = Date + PrepaymentGracePeriodDays

            If IsNull(Me.dLastPayment) Or Me.dLastPayment = "" Then
            LookUpPaymentLastDate
            Else
    LastPaymentDate = Me.dLastPayment
            End If

    Select Case MortgageCode
            Case 1, 3
    PayOffMultiFund
            Case 2, 4, 6
    PayOffMultiFund
            '    MsgBox "Pay Off Amount is not available for Mortgage Type Loan."
            '    Exit Sub
    End Select
    End Sub
    Private Sub PayOffMultiFund()

    InterestRate = Me.nInterestRate / (nLoanDaysInYear * 100)

    CheckPaymentHistory

            Me.txtUnpaidInterest = 0
    Me.txtDaysOfInterest = Me.txtPaymentReceivedDate - LastPaymentDate
            Me.txtInterest = SubfundInterest
            Me.txtPrincipal = SubfundPrincipal
            Me.txtTotalChargeFee = cTotalChargeBalance
            Me.txtReconveyanceFee = cReconveyanceFee
            Me.txtTotalAmount = SubfundPayOffAmount + cTotalChargeBalance + Me.txtReconveyanceFee
            Me.txtPerDiem = Round(SubfundPrincipal * InterestRate, 2)

    End Sub
    Private Sub btnClose_Click()
    DoCmd.Close
            End Sub
    Private Sub Form_Load()
    'Create an instance of our Class
    Me.Caption = Me.Caption & " --- " & Me.Name
            Set mc = New clsMonthCal
            ' Set the hWndForm Property
    mc.hWndForm = Me.hWnd
            End Sub
    Private Sub Form_Unload(Cancel As Integer)
    ' This is required in case user Closes Form with the Calendar still open. It also handles when the user closes the application with the Calendar still open.
    If Not mc Is Nothing Then
            If mc.IsCalendar Then
    Cancel = 1
            Exit Sub
            End If
    Set mc = Nothing
    End If
    End Sub
    Private Sub txtPaymentReceivedDate_AfterUpdate()

    Dim MyYear As String, MyMonth As String, MyDay As String, NewDate As Date
            MyYear = year(txtPaymentReceivedDate)
    MyMonth = Month(txtPaymentReceivedDate)
    MyDay = day(txtPaymentReceivedDate)
    NewDate = MyMonth & "/" & MyDay & "/" & "20" & Right(MyYear, 2)
    strToDate = NewDate
            txtPaymentReceivedDate = NewDate

    PayOffMultiFund

            Me.frmPayOffMFSub.Requery
            End Sub
    Private Sub txtPaymentReceivedDate_DblClick(Cancel As Integer)
    Dim blRet As Boolean
            Dim dtStart As Date, dtEnd As Date

            dtStart = Nz(Me.txtPaymentReceivedDate.Value, 0)
    dtEnd = 0

    Me.txtPaymentReceivedDate = dtStart
            PayOffMultiFund
    Me.frmPayOffMFSub.Requery

            End Sub

    Private Sub CheckPaymentHistory()
    Dim OHLoan1 As Recordset
            Set OHLoan1 = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)

    SubfundInterest = "0"
    SubfundPrincipal = "0"
    SubfundPayOffAmount = "0"

            Do Until OHLoan1.EOF
            Subfund = OHLoan1("sSubfund")

    LookUpPaymentMonth();

            SubfundInterest = SubfundInterest + LoanInterestAccrual
    SubfundPrincipal = SubfundPrincipal + PrincipalTotals
            SubfundPayOffAmount = SubfundPayOffAmount + LoanInterestAccrual + PrincipalTotals

    OHLoan1.Edit
            OHLoan1("cInterest") = LoanInterestAccrual
            OHLoan1("cPrincipal") = PrincipalTotals
            OHLoan1("cPayOffAmount") = LoanInterestAccrual + PrincipalTotals
            OHLoan1.Update

            OHLoan1.MoveNext
            Loop
    OHLoan1.Close
            Set OHLoan1 = Nothing
            End Sub

    Private void LookUpPaymentMonth() {

/*SELECT
tblLoanPayment.nLoanPaymentID,
tblLoanPayment.nLoanID,
tblLoanPayment.sSubfund,
tblLoanPayment.nMonth,
tblLoanPayment.sType,
tblLoanPayment.sPaymentType,
tblLoanPayment.dPaymentReceivedDate,
tblLoanPayment.cInterest,
tblLoanPayment.cPrincipal,
tblLoanPayment.dPaidToDate,
tblLoanPayment.cLateChargeFee,
tblLoanPayment.cReturnedCheckFee,
tblLoanPayment.cIMP,
tblLoanPayment.cIMPBalance,
tblLoanPayment.cReconveyanceFee,
tblLoanPayment.sNotes,
tblLoanPayment.cPaymentReceived,
tblLoanPayment.cInterestAccrual,
tblLoanPayment.cPrincipalBalance,
tblLoanPayment.cUnpaidLateChargeFee,
tblLoanPayment.cUnpaidReturnedCheckFee,
tblLoanPayment.cUnpaidLateChargeFeeHistory,
tblLoanPayment.cUnpaidReturnedCheckFeeHistory,
tblLoanPayment.sNotice,
tblLoanPayment.fReturnCheck,
tblLoanPayment.sAcceptedBy,
tblLoanPayment.dEnterDate,
tblLoanPayment.fDeleted
FROM
tblLoanPayment
WHERE
(((tblLoanPayment.fDeleted) = False));*/
//Order By [qryLoanPayment].[nLoanPaymentID] DESC, [qryLoanPayment].[sType]


    Dim OHLoan2 As Recordset, SQL2 As String, LastPaymentDate As Date
            SQL2 = "SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " AND sSubfund = '" & Subfund & "' ORDER BY nMonth DESC"
    Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
            If OHLoan2.EOF = True Then
            DisbursementInterestAccrual
            Else
    LastPaymentDate = OHLoan2("dPaymentReceivedDate")
    PrincipalTotals = OHLoan2("cPrincipalBalance")
    LoanInterestAccrual = OHLoan2("cInterestAccrual") + Round(PrincipalTotals * InterestRate * (Me.txtPaymentReceivedDate - LastPaymentDate), 2)
    End If


            End Sub
    Private Sub DisbursementInterestAccrual()
    Dim OHLoan13 As Recordset, SQL13 As String, PaymentReceivedDate As Date, PaymentReceived As Currency
            SQL13 = "SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & " AND sSubfund = '" & Subfund & "' ORDER BY dPaymentReceivedDate"
    Set OHLoan13 = CurrentDb().OpenRecordset(SQL13, dbOpenDynaset, dbSeeChanges)

            If OHLoan13.EOF Then
    LoanInterestAccrual = 0
    PrincipalTotals = 0
            Else
    LoanInterestAccrual = 0
    PrincipalTotals = 0
    OHLoan13.MoveFirst
            Do Until OHLoan13.EOF
            PaymentReceived = OHLoan13!cPaymentReceived
            PaymentReceivedDate = OHLoan13!dPaymentReceivedDate
            LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * (Me.txtPaymentReceivedDate - PaymentReceivedDate), 2)
    PrincipalTotals = PrincipalTotals + PaymentReceived
            OHLoan13.MoveNext
            Loop
    End If
    OHLoan13.Close
            Set OHLoan13 = Nothing
            End Sub
    Private Sub LookUpPaymentLastDate()
    Dim OHLoan4 As Recordset, SQL4 As String
            SQL4 = "SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & " ORDER BY dPaymentReceivedDate DESC"
    Set OHLoan4 = CurrentDb().OpenRecordset(SQL4, dbOpenDynaset, dbSeeChanges)
            If OHLoan4.EOF = True Then
            LastPaymentDate = Date
            Else
    LastPaymentDate = OHLoan4("dPaymentReceivedDate")
    End If
    OHLoan4.Close
            Set OHLoan4 = Nothing

            End Sub



}