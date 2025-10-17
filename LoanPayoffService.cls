/**
 * Created by peter on 10/16/2025.
 */

public with sharing class LoanPayoffService {

    Currency LoanBalance;
    Double InterestRate;
    Currency LoanInterest;
    Currency LoanInterestAccrual;
    Double Days;
    Integer PrepaymentGracePeriodDays;
    Date LastPaymentDate;
    Currency InterestAccrual;
    Integer nMonth;
    Currency UnpaidCharge;

    //Query on Load:
    /*SELECT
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
            (((tblLoan.fLoanMF) = False));*/

    Private void btnPrint_Click() {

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
        OHloan("cTotalChargeFee") = Me.txtTotalChargeFee
        OHloan("cPerDiem") = Me.txtPerDiem

        OHloan. Update
                OHloan.Close
        Set OHloan = Nothing

        DoCmd.Close

                DoCmd. OpenReport "rpt4LoanPayOff", acViewPreview

    }

    Private void cmdReconveyanceFee_Click() {
        txtReconveyanceFee = cReconveyanceFee
        txtTotalAmount = txtTotalAmount + txtReconveyanceFee
        cmdReconveyanceZero.Visible = True
        cmdReconveyanceFee.Visible = False
    }
        Private void cmdReconveyanceZero_Click() {
        txtTotalAmount = txtTotalAmount - txtReconveyanceFee
        txtReconveyanceFee = 0
        cmdReconveyanceZero.Visible = False
        cmdReconveyanceFee.Visible = True
    }

    Private void Form_Current() {
        Me.Recalc
    }

    Private void Form_Load() {
        'Create an instance of our Class
        Me.Caption = Me.Caption & " --- " & Me. Name
        Set mc = New clsMonthCal
        ' Set the hWndForm Property
        mc.hWndForm = Me.hWnd
    }
        Private void Form_Unload(Integer Cancel) {
            ' This is required in case user Closes Form with the Calendar still open. It also handles when the user closes the application with the Calendar still open.
        If Not mc Is Nothing Then
        If mc.IsCalendar Then
        Cancel = 1
        Exit Sub
        End If
        Set mc = Nothing
        End If
    }

    Private void Form_Open(Integer Cancel) {

        If nPrepaymentGracePeriodDays = "" Then PrepaymentGracePeriodDays = "0"
        Else PrepaymentGracePeriodDays = nPrepaymentGracePeriodDays

        Me.txtPaymentReceivedDate = Date //Pay Off Date on Form
        Me.txtReconveyanceFee = cReconveyanceFee
        'InterestRate = Format(Me.nInterestRate / (nLoanDaysInYear * 100), "##0.0000")
        InterestRate = Me.nInterestRate / (nLoanDaysInYear * 100) //Daily Interest Rate
        LoanBalance = Me.cPrincipalBalance
        LoanInterest = Format(LoanBalance * nInterestRate / (nLoanDaysInYear * 100), "##0.0000") //Daily Interest Accrual

        If IsNull(Me.dLastPayment) Or Me.dLastPayment = "" Then
        LookUpPaymentLastDate
        Else
        LastPaymentDate = Me.dLastPayment
        End If

            Select Case MortgageCode
                Case 1, 3
        LookUpPaymentMonth();
        Code1();
        Case 2, 4, 6
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        Code2
        End Select

    }
        Private void Code1() {

                        If nMonth = 0 {
                    CheckInterestAccrual();

                        Me. txtTotalAmount = LoanBalance + LoanInterestAccrual + cTotalChargeBalance + Me.txtReconveyanceFee
                        txtUnpaidInterest = 0
                Me.txtDaysOfInterest = Round((Me.txtPaymentReceivedDate - LastPaymentDate) * nLoanDaysInYear / 365, 0)
                Me.txtInterest = LoanInterestAccrual
                        Me. txtPrincipal = LoanBalance
                        Me. txtTotalChargeFee = cTotalChargeBalance
                        Me. txtPerDiem = LoanInterest
                    }
            else {
                    //Me.txtTotalAmount = Pay Off Amount
            Me.txtTotalAmount = LoanBalance + Round(LoanInterest * Days, 2) + cTotalChargeBalance + Me.txtReconveyanceFee + InterestAccrual
            txtUnpaidInterest = InterestAccrual; //Unpaid Interest on Form
            Me.txtDaysOfInterest = Round(Days, 0) //Days of Interest on Form
            Me.txtInterest = Round(LoanInterest * Days, 2) //Interest Field on Form
            Me.txtPrincipal = LoanBalance //Principal on Form
            Me.txtTotalChargeFee = cTotalChargeBalance //Unpaid Charges
            Me.txtPerDiem = LoanInterest //Per Diem on Form
            }

    }
    Private void Code2() {
        Dim MonthLateFee As Integer
        'If txtPaymentReceivedDate <= dLastPayment Then
        '    Me.txtTotalAmount = LoanBalance + cTotalChargeBalance + Me.txtReconveyanceFee
        '    txtUnpaidInterest = 0
        '    Me.txtDaysOfInterest = 0
        '    Me.txtInterest = 0
        '    Me.txtPrincipal = LoanBalance
        '    Me.txtTotalChargeFee = cTotalChargeBalance
        '    Me.txtPerDiem = LoanInterest
        'Else
        txtUnpaidInterest = 0
        Me.txtDaysOfInterest = Days
        Me.txtInterest = Round(LoanInterest * Days, 2)
        Me.txtPrincipal = LoanBalance

        Select Case MortgageCode
        Case 2
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + PrepaymentGracePeriodDays) Then
        MonthLateFee = DateDiff("m", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("m", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            Case 4
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + PrepaymentGracePeriodDays) Then
        MonthLateFee = DateDiff("yyyy", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("yyyy", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            Case 6
        If day(txtPaymentReceivedDate) >= day(Me.dLastPayment + PrepaymentGracePeriodDays) Then
        MonthLateFee = DateDiff("q", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate)
        Else
        MonthLateFee = DateDiff("q", (Me.dLastPayment + PrepaymentGracePeriodDays), txtPaymentReceivedDate) - 1
        End If
            End Select

        If MonthLateFee > 0 Then
        Me.txtTotalChargeFee = cTotalChargeBalance + MonthLateFee * Me.cLateChargeFee
        Else
        Me.txtTotalChargeFee = cTotalChargeBalance
        End If

            Me.txtTotalAmount = LoanBalance + Round(LoanInterest * Days, 2) + Me.txtTotalChargeFee + Me.txtReconveyanceFee
            Me.txtPerDiem = LoanInterest
            'End If
    }
    Private void CheckInterestAccrual() {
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
        LoanInterestAccrual = LoanInterestAccrual + Round(PaymentReceived * InterestRate * ( (Me.txtPaymentReceivedDate - PaymentReceivedDate) * nLoanDaysInYear / 365), 2)
        OHloan3.MoveNext
        Loop
        End If

    }
        Private void btnClose_Click() {
        DoCmd.Close
    }

    Private void txtPaymentReceivedDate_AfterUpdate() {

        Dim MyYear As String, MyMonth As String, MyDay As String, NewDate As Date
        MyYear = year(txtPaymentReceivedDate)
        MyMonth = Month(txtPaymentReceivedDate)
        MyDay = day(txtPaymentReceivedDate)
        NewDate = MyMonth & "/" & MyDay & "/" & "20" & Right(MyYear, 2)
        txtPaymentReceivedDate = NewDate

        Select Case MortgageCode
        Case 1, 3
        LookUpPaymentMonth
        Code1();
        Case 2, 4, 6
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        Code2
        End Select

    }
    Private void txtPaymentReceivedDate_DblClick(Integer Cancel) {
        Boolean blRet;
        Date dtStart;
        Date dtEnd;

        dtStart = Nz(Me.txtPaymentReceivedDate.Value, 0)
        dtEnd = 0

        Me.txtPaymentReceivedDate = dtStart

        Select Case MortgageCode
        Case 1, 3
        LookUpPaymentMonth
        Code1
        Case 2, 4, 6
        Days = Me.txtPaymentReceivedDate - LastPaymentDate
        Code2
        End Select


    }
    Private void LookUpPaymentMonth() {
        Dim OHLoan2 As Recordset, SQL2 As String
        SQL2 = " SELECT qryLoanPayment.* FROM qryLoanPayment WHERE nLoanID = " & Me.nLoanID & " ORDER BY nMonth DESC "
        Set OHLoan2 = CurrentDb().OpenRecordset(SQL2, dbOpenDynaset, dbSeeChanges)
        If OHLoan2.EOF = True Then
        nMonth = 0
        Else
        nMonth = OHLoan2("nMonth")
        LastPaymentDate = OHLoan2("dPaymentReceivedDate")
        InterestAccrual = OHLoan2("cInterestAccrual")
        Days = (Me.txtPaymentReceivedDate - LastPaymentDate) * nLoanDaysInYear / 365
        End If


    }
    Private void LookUpPaymentLastDate() {
        Dim OHLoan4 As Recordset, SQL4 As String
        SQL4 = " SELECT qryCashPayment.* FROM qryCashPayment WHERE nLoanID = " & Me.nLoanID & " ORDER BY dPaymentReceivedDate DESC "
        Set OHLoan4 = CurrentDb().OpenRecordset(SQL4, dbOpenDynaset, dbSeeChanges)
        If OHLoan4.EOF = True Then
        LastPaymentDate = Date
        Else
        LastPaymentDate = OHLoan4("dPaymentReceivedDate")
        End If


    }
    Private void  txtTotalChargeFee_AfterUpdate() {
        txtTotalAmount = txtTotalAmount - UnpaidCharge + txtTotalChargeFee;
    }
        Private void txtTotalChargeFee_GotFocus() {
        UnpaidCharge = txtTotalChargeFee;
    }

}