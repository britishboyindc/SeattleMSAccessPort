/**
 * Created by peter on 10/16/2025.
 */

public with sharing class LoanPaymentServiceMF {

    /* SELECT[qryfrmLoanPaymentMF].[nLoanID]
            tblLoan.nLoanID,
    tblLoan.sLoanID,
    IIf(
            IsNull([sFirstName]),
    [sLastName],
            (
            [sLastName] & ", " & [sFirstName] & " " & [sMiddleInitial]
            )
            ) AS Name,
    tblLoan.sProjectName,
    tblLoan.sAddress,
    tblLoan.sCity,
    tblLoan.sState,
    tblLoan.sZipCode,
    tblLoan.sLoanType,
    tblLoan.cLoanAmount,
    tblLoan.cLateChargeFee,
    tblLoan.cReturnedCheckFee,
    tblLoan.dFirstPayment,
    tblLoan.dLastPayment,
    tblLoan.dNextDuePayment,
    tblLoan.cPaymentDue,
    tblLoan.cTotalPayment,
    tblLoan.cTotalInterest,
    tblLoan.cPrincipalBalance,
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
            (
            [cUnpaidReturnedCheckFee] + [cUnpaidLateChargeFee]
            ) AS cTotalChargeBalance
            FROM
    tblLoan
            INNER JOIN tblCustomer ON tblLoan.nCustomerID = tblCustomer.nCustomerID
            WHERE
            (
            ((tblLoan.fLoanMF) = True)
            AND ((tblLoan.fCancellation) = False)
            );*/

    Private nMonth As Integer,
    LastPaymentDate As Date,
    OldInterestAccrual As Currency
    Private LoanInterestAccrual As Currency,
    PrincipalTotals As Currency
    Private PaymentDue As Currency,
    PaidToDate As Date,
    LoanBalance As Currency,
    NewLoanInterestAccrual As Currency
            Subfund As String,
    SubfundPaymentReceived As Double,
    SubfundInterest As Currency,
    SubfundPrincipal As Currency,
    SubfundCharge As Currency
    Private InterestRate As Double,
    LoanInterest As Currency
    Private LoanPrincipal As Currency,
    TotalAmount As Currency,
    GraceDays As Integer

    Private Sub btnApply_Click() {

        'If IsNull(txtTotalAmount) Or txtTotalAmount = 0 Then
        '    MsgBox "Please Enter a Valid Total Payment Amount.", vbExclamation, "OH Loan"
        '    Exit Sub
        'End If

        If IsNull(txtPaidToDate) Then
        MsgBox " Please Enter a Valid Payment Due Date.", vbExclamation, " OH Loan"
        Exit Sub
        End If

        If IsNull(txtPaymentReceivedDate) Then txtPaymentReceivedDate = Date

        Dim TransactionDate As Date,
        PrintingDate As Date
        TransactionDate = txtPaymentReceivedDate

        If TransactionDate < YearClosedDate Then
        MsgBox " Invalid Transaction Date because the Year has been closed. ", vbExclamation, " OH Loan"
        Exit Sub
        End If

        CheckTotals();
        If ValidTotals = True Then
        //Process each record in qryLoanSubFund
        CheckPaymentHistory();

        //Refresh Parent Form and Sub Form
        Forms!frmLoan.Form.Recalc
        Forms!frmLoan.fsubLoan_LoanPayment.Requery

        ActivityTracking
        DoCmd.Close
        Forms!frmLoan.Form.Requery
        Else
        MsgBox "Please Match Individual Fund Amount with Total Amount.", vbExclamation, "OH Loan"
        Exit Sub
        End If

    }


    Private Sub CheckPaymentHistory() {
        //tblLoanSubFund - is a temp local table in MS Access
        //So no filter required because it should only contain the records for this loan
        //It is populated by the parent loanForm when you click the Payment button
        //As user update the child table, it writes to this temp table, and then here, we process the current data in it
        Dim OHLoan33 As Recordset
                Set OHLoan33 = CurrentDb().OpenRecordset("qryLoanSubFund", dbOpenDynaset, dbSeeChanges)
        /*SELECT
        tblLoanSubFund.nLoanID,
        tblLoanSubFund.sSubfund,
        tblLoanSubFund.sSubfundDescription,
        tblLoanSubFund.cPaymentReceived,
        tblLoanSubFund.cInterest,
        tblLoanSubFund.cPrincipal,
        tblLoanSubFund.cPayOffAmount,
        tblLoanSubFund.cCharge
        FROM
        tblLoanSubFund
        WHERE
        (((tblLoanSubFund.cPaymentReceived) <> 0));*/

        Do Until OHLoan33. EOF
                Subfund = OHLoan33(" sSubfund")
                SubfundPaymentReceived = OHLoan33("cPaymentReceived")
                SubfundInterest = OHLoan33("cInterest")
                SubfundPrincipal = OHLoan33("cPrincipal")
                SubfundCharge = OHLoan33("cCharge")
                LookUpPaymentMonth(); //Lookup payment for funding source from from tblLoanPayment
                //This then calls Payment Accept - which creates a new record in tblLoanPayment for the current Funding Source
                EditLoanFundSources();
        OHLoan33.MoveNext
        Loop
    }

    Private Sub LookUpPaymentMonth() {

        InterestRate = Me.nInterestRate / nLoanDaysInYear / 100

        Dim OHLoan2 As Recordset, SQL2 As String
        SQL2 = " SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " AND sSubfund = '" & Subfund & "' ORDER BY tblLoanPayment.nMonth DESC "
        Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
        If OHLoan2.EOF = True Then
        nMonth = 0
        DistursementInterestAccrual
        Else
        nMonth = OHLoan2("nMonth")
        LastPaymentDate = OHLoan2("dPaymentReceivedDate")
        PrincipalTotals = OHLoan2("cPrincipalBalance")
        LoanInterestAccrual = OHLoan2("cInterestAccrual") + Round(PrincipalTotals * InterestRate * (Me.txtPaymentReceivedDate - LastPaymentDate), 2)
        End If

            PaymentAccept();
        EditLoan();
    }

    Private Sub EditLoanFundSources()
    Dim OHLoan23 As Recordset, SQL23 As String
            SQL23 = " SELECT tblLoanFundSources.* FROM tblLoanFundSources WHERE nLoanID = " & Me.nLoanID & " AND sSubfund = '" & Subfund & "'"
    Set OHLoan23 = CurrentDb().OpenRecordset(SQL23, dbOpenDynaset, dbSeeChanges)

    OHLoan23.Edit
            OHLoan23("cPrincipalBalance") = OHLoan23("cPrincipalBalance") - SubfundPrincipal
            OHLoan23. Update

            OHLoan23. Close
            Set OHLoan23 = Nothing

}

Private Sub PaymentAccept()
Dim OHloan As Recordset
        Set OHloan = CurrentDb() .OpenRecordset("tblLoanPayment", dbOpenDynaset, dbSeeChanges)

OHloan.AddNew
OHloan("nLoanID") = Me.nLoanID
OHloan("nMonth") = nMonth + 1
OHloan("sType") = " Payment"
If SubfundCharge > 0 Then
OHloan("sNotice") = "*"
Else
OHloan("sNotice") = " "
End If
    OHloan("sSubfund") = Subfund
    OHloan("dPaymentReceivedDate") = Me.txtPaymentReceivedDate
    OHloan("cIMP") = "0"
    OHloan("cInterest") = SubfundInterest
    OHloan("cPrincipal") = SubfundPrincipal
    OHloan("dPaidToDate") = Me.txtPaidToDate
    OHloan("cLateChargeFee") = SubfundCharge
    OHloan("cReturnedCheckFee") = "0"
    OHloan("cUnpaidLateChargeFee") = "0"
    OHloan("cUnpaidReturnedCheckFee") = "0"

If txtReconveyanceFee = "0" Then
OHloan("cReconveyanceFee") = "0"
Else
OHloan("cReconveyanceFee") = txtReconveyanceFee
txtReconveyanceFee = "0"
End If

    OHloan("cPaymentReceived") = SubfundPaymentReceived + txtReconveyanceFee
    OHloan("cInterestAccrual") = LoanInterestAccrual - SubfundInterest
    OHloan("cPrincipalBalance") = PrincipalTotals - SubfundPrincipal
    OHloan("sPaymentType") = Me.CombCashType
    OHloan("sAcceptedBy") = EmployeeName
    OHloan("dEnterDate") = Date
    OHloan. Update
        OHloan. Close
Set OHloan = Nothing

}
Private Sub EditLoan() {
Dim OHLoan1 As Recordset, SQL1 As String
SQL1 = " SELECT tblLoan.* FROM tblLoan WHERE nLoanID = " & Me.nLoanID & ""
Set OHLoan1 = CurrentDb().OpenRecordset(SQL1, dbOpenDynaset, dbSeeChanges)

OHLoan1.Edit
OHLoan1("cPrincipalBalance") = OHLoan1("cPrincipalBalance") - SubfundPrincipal
OHLoan1("dLastPayment") = Me.txtPaidToDate

Select Case MortgageCode
Case 1, 4
OHLoan1("dNextDuePayment") = DateAdd("yyyy", 1, Me.txtPaidToDate)
Case 2, 3
OHLoan1("dNextDuePayment") = DateAdd("m", 1, Me.txtPaidToDate)
End Select

OHLoan1("cTotalPayment") = OHLoan1("cTotalPayment") + SubfundPrincipal + SubfundInterest
OHLoan1("cTotalInterest") = OHLoan1("cTotalInterest") + SubfundInterest
OHLoan1("cUnpaidLateChargeFee") = OHLoan1("cUnpaidLateChargeFee") + SubfundCharge
OHLoan1("fLoanPayment") = True

If CombPaymentType = "2" Then
OHLoan1("sLoanStatus") = "2"
OHLoan1("dLoanCloseDate") = txtPaymentReceivedDate
End If

OHLoan1.Update

OHLoan1. Close
Set OHLoan1 = Nothing

}
        Private Sub DistursementInterestAccrual()
Dim OHLoan13 As Recordset, SQL13 As String, PaymentReceivedDate As Date, PaymentReceived As Currency

SQL13 = " SELECT tblCashPayment.* FROM tblCashPayment WHERE nLoanID = " & Me.nLoanID & " AND sSubfund = '" & Subfund & "' ORDER BY dPaymentReceivedDate"
Set OHLoan13 = CurrentDb().OpenRecordset(SQL13, dbOpenDynaset, dbSeeChanges)

If OHLoan13.EOF Then
LoanInterestAccrual = 0
PrincipalTotals = 0
Else
LoanInterestAccrual = 0
PrincipalTotals = 0
OHLoan13.MoveFirst
Do Until OHLoan13. EOF
        PaymentReceived = OHLoan13 !cPaymentReceived
PaymentReceivedDate = OHLoan13!dPaymentReceivedDate
LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * (Me.txtPaymentReceivedDate - PaymentReceivedDate), 2)
PrincipalTotals = PrincipalTotals + PaymentReceived
OHLoan13.MoveNext
Loop
End If
    OHLoan13.Close
            Set OHLoan13 = Nothing

End Sub
Private Sub CheckTotals() {
Dim OHloan3 As Recordset, Totals As Currency
Set OHloan3 = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)

If OHloan3.EOF = True Then
Totals = "0"
Else
Do Until OHloan3. EOF
        Totals = Totals + OHloan3 !cPaymentReceived
OHloan3.MoveNext
Loop
End If

    If (txtTotalAmount - txtReconveyanceFee) = Totals Then
ValidTotals = True
Else
ValidTotals = False
End If

}

    Private Sub CombPaymentType_AfterUpdate()
    Select Case CombPaymentType
            Case 1
    Payment
            Case 2
    PayOff
            Case 7
    WriteOff
            End Select
            End Sub
    Private Sub Form_Open(Cancel As Integer)
    Payment

            If ProgramType = "HB" Then
            EditSubFundRatio
    txtInterest.Locked = False
    txtPrincipal.Locked = False
    txtTotalChargeFee.Locked = False

    txtTotalAmount = cPaymentDue
            OpenPage

            Else
    PaymentTotalBalance = 0
    Me.txtTotalAmount = "$0.00"
    Me.txtInterest = "$0.00"
    Me.txtPrincipal = "$0.00"
    Me.txtTotalChargeFee = "$0.00"
    Me.txtPaidToDate = Me.txtPaymentReceivedDate
            End If

    Me.txtPaymentReceivedDate.SetFocus

            End Sub
    Private Sub OpenPage()
    'txtTotalAmount = cPaymentDue
    txtCurrentPrincipal = cPrincipalBalance
            InterestRate = Me.nInterestRate / nLoanDaysInYear / 100

            If PaymentDate = "" Then Me.txtPaymentReceivedDate = Date Else Me.txtPaymentReceivedDate = PaymentDate


            LookUpPaymentLastMonth

    Select Case MortgageCode
            Case 1, 3
    Code1
            Case 2, 4
    Code2
            End Select

            Me.txtInterest = Round(LoanInterest, 2)
    Me.txtPrincipal = Round(LoanPrincipal, 2)
    Me.txtPaidToDate = PaidToDate
            '    Me.txtLateChargeFee = 0
            '    Me.txtReturnedCheckFee = 0
            '    Me.txtIMP = 0
            '    Me.txtReconveyanceFee = 0
            '    Me.txtUnpaidReturnedCheckFee = 0
            '    Me.txtNetBalance = 0
    Me.txtPrincipalBalance = txtCurrentPrincipal - txtPrincipal
            EditSubFundPayment
    PaymentTotalBalance = txtTotalAmount - txtReconveyanceFee - txtTotalChargeFee
            Me.frmLoanPaymentMFSub.Requery

            End Sub
    Private Sub LookUpPaymentLastMonth()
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
    OHLoan2.Close
            Set OHLoan2 = Nothing
            End Sub
    Private Sub Code1()

    PaymentDue = Me.cPaymentDue
            PaidToDate = Me.dNextDuePayment
    InterestRate = Me.nInterestRate / nLoanDaysInYear / 100
    LoanBalance = Me.cPrincipalBalance
            txtPaidToDate = txtPaymentReceivedDate

            If nMonth = 0 Then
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
            Else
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

    End Sub
    Private Sub CheckInterestAccrual()
    Dim OHloan3 As Recordset, SQL3 As String, PaymentReceivedDate As Date, PaymentReceived As Currency
            SQL3 = "SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & ""
    Set OHloan3 = CurrentDb().OpenRecordset(SQL3, dbOpenDynaset, dbSeeChanges)

    LoanInterestAccrual = 0
            Do Until OHloan3.EOF
            PaymentReceived = OHloan3!cPaymentReceived
            PaymentReceivedDate = OHloan3!dPaymentReceivedDate
            LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * (Me.txtPaymentReceivedDate - PaymentReceivedDate), 2)
    OHloan3.MoveNext
            Loop

    OHloan3.Close
            Set OHloan3 = Nothing
            End Sub
    Private Sub btnClose_Click()
    DoCmd.Close
            End Sub
    Private Sub ActivityTracking()
    sApplication = "Loan Payment"
    LoanID = Me.nLoanID
            sTrackingAction = "Payment Date and Amount: " & PaymentDate & " and " & txtTotalAmount
            TrackingReport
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

    Private Sub txtInterest_AfterUpdate()
    If ProgramType = "HB" Then
            txtPrincipal = txtTotalAmount - txtInterest - txtReconveyanceFee - txtTotalChargeFee
    EditSubFundPayment
            Me.frmLoanPaymentMFSub.Requery
            End If
    End Sub

    Private Sub txtPaidToDate_AfterUpdate()

    Dim MyYear As String, MyMonth As String, MyDay As String, NewDate As String
            If txtPaidToDate < dLoanStart Then
    MyYear = year(txtPaidToDate)
    MyMonth = Month(txtPaidToDate)
    MyDay = day(txtPaymentReceivedDate)
    NewDate = MyMonth & "/" & MyDay & "/" & "20" & Right(MyYear, 2)
    txtPaidToDate = CDate(NewDate)
    End If

    End Sub
    Private Sub txtPaymentReceivedDate_AfterUpdate()

    PaymentDate = Me.txtPaymentReceivedDate
            txtPaidToDate = Me.txtPaymentReceivedDate

            If ProgramType = "HB" Then
            OpenPage
    End If

    Me.txtTotalAmount.SetFocus
            End Sub
    Private Sub txtPaymentReceivedDate_DblClick(Cancel As Integer)
    Dim blRet As Boolean
            Dim dtStart As Date, dtEnd As Date

            dtStart = Nz(Me.txtPaymentReceivedDate.Value, 0)
    dtEnd = 0


    Me.txtPaymentReceivedDate = dtStart
            PaymentDate = dtStart
    txtPaidToDate = dtStart


            Me.txtTotalAmount.SetFocus

            End Sub
    Private Sub txtReconveyanceFee_AfterUpdate()
    PaymentTotalBalance = txtTotalAmount - txtReconveyanceFee - txtTotalChargeFee
            Me.frmLoanPaymentMFSub.Requery
            Me.frmLoanPaymentMFSub.SetFocus
            End Sub
    Private Sub txtTotalAmount_AfterUpdate()

    If ProgramType = "HB" Then
            OpenPage
            Else
    PaymentTotalBalance = txtTotalAmount - txtReconveyanceFee - txtTotalChargeFee
            Me.frmLoanPaymentMFSub.Requery
            Me.frmLoanPaymentMFSub.SetFocus
            End If

    End Sub
    Private Sub Payment()
    txtReconveyanceFee.Visible = False
    txtReconveyanceFee = "0"

    txtNotes.Visible = False
    End Sub
    Private Sub PayOff()
    txtReconveyanceFee.Visible = True
    txtReconveyanceFee = cReconveyanceFee
            txtNotes.Visible = True
    txtNotes = "Payoff By Customer"
    End Sub
    Private Sub WriteOff()
    txtReconveyanceFee.Visible = True
    txtReconveyanceFee = cReconveyanceFee
            txtNotes.Visible = True
    txtNotes = "Write Off By OH"
    End Sub
    Private Sub EditSubFundRatio()
    Dim OHLoan34 As Recordset, SubFundTotal As Currency
            Set OHLoan34 = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)

    SubFundTotal = 0
    OHLoan34.MoveFirst
            Do Until OHLoan34.EOF
            SubFundTotal = SubFundTotal + OHLoan34!cPrincipalBalance
            OHLoan34.MoveNext
            Loop

            If SubFundTotal = "0" Then
            MsgBox "Principal Balance is ZERO !"
            Exit Sub
            Else

    OHLoan34.MoveFirst
            Do Until OHLoan34.EOF
            OHLoan34.Edit
            OHLoan34("nSubfundRatio") = Round(OHLoan34("cPrincipalBalance") / SubFundTotal, 10)
    OHLoan34.Update
            OHLoan34.MoveNext
            Loop

    End If

    OHLoan34.Close
            Set OHLoan34 = Nothing
            End Sub
    Private Sub EditSubFundPayment()
    Dim OHLoan35 As Recordset, SubFundTotal As Currency
            Set OHLoan35 = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)

    OHLoan35.MoveFirst
            Do Until OHLoan35.EOF
            OHLoan35.Edit
            OHLoan35("cPrincipal") = Format(OHLoan35("nSubfundRatio") * txtPrincipal, "##0.00")
    OHLoan35("cInterest") = Format(OHLoan35("nSubfundRatio") * txtInterest, "##0.00")
    OHLoan35("cCharge") = Format(OHLoan35("nSubfundRatio") * txtTotalChargeFee, "##0.00")
    OHLoan35("cPaymentReceived") = OHLoan35("cPrincipal") + OHLoan35("cInterest") + OHLoan35("cCharge")
    OHLoan35.Update
            OHLoan35.MoveNext
            Loop
    OHLoan35.Close
            Set OHLoan35 = Nothing
            End Sub
    Private Sub Code2()
    PaymentDue = Me.cPaymentDue
            PaidToDate = Me.dNextDuePayment
    InterestRate = Format((nInterestRate / 1200), "##0.0000")
    LoanBalance = Round(cPrincipalBalance, 2)
    Me.txtPaidToDate = PaidToDate
            LoanInterest = Format(LoanBalance * nInterestRate / 1200, "##0.00")
    LoanPrincipal = txtTotalAmount - LoanInterest
            End Sub


}

//MFSub
//Use tblLoanSubFund
Option Compare Database
        Option Explicit
Private InterestTotals As Currency, PrincipalTotals As Currency, ChargeTotals As Currency
Private Sub cCharge_AfterUpdate()
cPaymentReceived = cInterest + cPrincipal + cCharge
Me.Refresh

CheckChargeTotals
Form_frmLoanPaymentMF.txtTotalChargeFee = ChargeTotals
End Sub
Private Sub cInterest_AfterUpdate()
cPaymentReceived = cInterest + cPrincipal + cCharge
Me.Refresh

CheckInterestTotals
Form_frmLoanPaymentMF.txtInterest = InterestTotals
End Sub
Private Sub cPrincipal_AfterUpdate()
cPaymentReceived = cInterest + cPrincipal + cCharge
Me.Refresh

CheckPrincipaTotals
Form_frmLoanPaymentMF.txtPrincipal = PrincipalTotals
End Sub
Private Sub CheckPrincipaTotals()
Dim OHloan As Recordset
Set OHloan = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)
PrincipalTotals = 0
Do Until OHloan.EOF
        PrincipalTotals = PrincipalTotals + OHloan!cPrincipal
OHloan.MoveNext
Loop
OHloan.Close
Set OHloan = Nothing

End Sub
Private Sub CheckInterestTotals()
Dim OHloan As Recordset
Set OHloan = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)
InterestTotals = 0
Do Until OHloan.EOF
        InterestTotals = InterestTotals + OHloan!cInterest
OHloan.MoveNext
Loop
OHloan.Close
Set OHloan = Nothing

End Sub
Private Sub CheckChargeTotals()
Dim OHloan As Recordset
Set OHloan = CurrentDb().OpenRecordset("tblLoanSubFund", dbOpenDynaset, dbSeeChanges)
ChargeTotals = 0
Do Until OHloan.EOF
        ChargeTotals = ChargeTotals + OHloan!cCharge
OHloan.MoveNext
Loop
OHloan.Close
Set OHloan = Nothing

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
Select Case KeyCode
Case vbKeyUp
KeyCode = 0
On Error Resume Next
DoCmd.GoToRecord acActiveDataObject, , acPrevious

Case vbKeyDown
KeyCode = 0
On Error Resume Next
DoCmd.GoToRecord acActiveDataObject, , acNext
End Select
End Sub
