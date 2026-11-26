# Script to import CSV to QB.

import click
import csv
import locale
import os
import re
import sys
import traceback
from contextlib import contextmanager, nullcontext
from datetime import datetime
from pathlib import Path
from win32com.client import Dispatch

import QBComTypes as qb

def Error(message: str):
    """Log errors to stderr with traceback."""
    click.secho(f"Error: {message}", fg='red', err=True)
    context = click.get_current_context(silent=True)
    if context and context.params.get('debug') and sys.exc_info()[0] is not None:
        click.secho(traceback.format_exc(), fg='red', err=True)

def KeysLower(inDict: dict) -> dict:
    return {k.lower(): KeysLower(v) if isinstance(v, dict) else v for k, v in inDict.items()}


class CSVTransaction(dict):
    def __init__(self, values: dict, line: int):
        super().__init__(values)
        self.line = line


def DescribeTransaction(trans: CSVTransaction, reimbursement: bool) -> str:
    vendor = "requester" if reimbursement else "accounting vendor name"
    date = "expense date" if reimbursement else "transaction date"
    amount = "subtotal" if reimbursement else "transaction subtotal dollars"
    total = "total" if reimbursement else "total dollars"
    return (
        f"CSV line {trans.line} (record ending line; vendor/requester={trans.get(vendor)!r}, "
        f"date={trans.get(date)!r}, amount={trans.get(amount)!r}, total={trans.get(total)!r})"
    )


@contextmanager
def TransactionContext(trans: CSVTransaction, reimbursement: bool):
    try:
        yield
    except Exception as e:
        raise RuntimeError(f"{DescribeTransaction(trans, reimbursement)}: {e}") from e


def ParseNumber(trans: dict, field: str):
    value = trans.get(field, 0)
    try:
        return locale.atof(value)
    except (ValueError, TypeError) as e:
        raise type(e)(f"invalid number in {field}: {value!r} ({e})") from e


def ParseDate(trans: dict, field: str, date_format: str):
    value = trans[field]
    try:
        return datetime.strptime(value, date_format)
    except (ValueError, TypeError) as e:
        raise ValueError(f"invalid {field}: {value!r}; expected format {date_format} ({e})") from e

def LoadListsFromQB(
    sessionManager: qb.IQBSessionManager,
) -> tuple[list[str], list[str]]:
    """Load lists from QuickBooks."""

    requestMsgSet = sessionManager.CreateMsgSetRequest("CA", 16, 0)
    requestMsgSet.Attributes.OnError = qb.constants.roeContinue

    accountQueryRq = requestMsgSet.AppendAccountQueryRq()
    accountQueryRq.ORAccountListQuery.AccountListFilter.ActiveStatus.SetValue(
        qb.constants.asActiveOnly
    )

    vendorQueryRq = requestMsgSet.AppendVendorQueryRq()
    vendorQueryRq.ORVendorListQuery.VendorListFilter.ActiveStatus.SetValue(
        qb.constants.asActiveOnly
    )

    responseMsgSet = sessionManager.DoRequests(requestMsgSet)

    acctList = qb.IAccountRetList(responseMsgSet.ResponseList.GetAt(0).Detail)
    vendorList = qb.IVendorRetList(responseMsgSet.ResponseList.GetAt(1).Detail)

    validAccounts = [acct.FullName.GetValue() for acct in acctList]
    validVendors = [vendor.Name.GetValue() for vendor in vendorList]

    return validAccounts, validVendors


def VerifyCSVKeys(transactions: list[dict], reimbursement: bool, maxSplits: int | None = None) -> bool:
    """Verify that all required keys exist in the CSV transactions."""
    if not transactions:
        Error("No transactions found in CSV")
        return False

    first_trans = transactions[0]
    missing_keys = []

    # Common required keys for both types
    required_keys = ["description"]

    if reimbursement:
        # Reimbursement specific keys
        required_keys.extend([
            "expense date",
            "total",
            "subtotal",
            "tax",
            "requester",
            "gl code id"
        ])
    else:
        # Transaction specific keys
        required_keys.extend([
            "transaction date",
            "accounting vendor name",
            "total dollars",
            "transaction subtotal dollars",
            "transaction tax dollars",
            "gl code id"
        ])
        
        # Split transaction keys if needed
        if maxSplits:
            for i in range(1, maxSplits + 1):
                split_keys = [
                    f"line item {i} gl code id",
                    f"line item {i} description",
                    f"line item {i} amount",
                    f"line item {i} tax amount"
                ]
                required_keys.extend(split_keys)

    # Check for missing keys
    for key in required_keys:
        if key not in first_trans:
            missing_keys.append(key)

    if missing_keys:
        Error(f"Missing required keys in CSV header (line 1): {', '.join(missing_keys)}")
        return False

    return True

def PreCheck(
    sessionManager: qb.IQBSessionManager,
    transactions: list[dict],
    reimbursement: bool,
    maxSplits: int | None = None,
) -> bool:
    """Pre-check the CSV file for valid accounts and vendors."""
    click.echo("Loading active QuickBooks accounts and vendors for pre-check...")
    try:
        validAccounts, validVendors = LoadListsFromQB(sessionManager)
    except Exception as e:
        raise RuntimeError(f"Unable to load QuickBooks accounts and vendors: {e}") from e

    good = True

    vendorName = "requester" if reimbursement else "accounting vendor name"
    
    # loop through transactions and check for bad accounts and vendors
    for t in transactions:
        with TransactionContext(t, reimbursement):
            description = DescribeTransaction(t, reimbursement)
            if t[vendorName] not in validVendors:
                Error(f'{description}: invalid {vendorName}: "{t[vendorName]}" (not an active QuickBooks vendor)')
                good = False

            if maxSplits and t['line item 1 amount'] != "": # if the csv has splits, check if this transaction does
                for i in range(1, maxSplits + 1):
                    if t[f"line item {i} amount"] != "": # the determining factor for whether a split exist is if it has an amount
                        if t[f"line item {i} gl code id"] not in validAccounts:
                            Error(f'{description}: invalid gl code id: "{t[f"line item {i} gl code id"]}" in split {i} (not an active QuickBooks account)')
                            good = False
            else: # this transaction doesn't have splits
                if t["gl code id"] not in validAccounts:
                    Error(f'{description}: invalid gl code id: {t["gl code id"]!r} (not an active QuickBooks account)')
                    good = False

    return good


def WalkRs(respMsgSet: qb.IMsgSetResponse, transactions: list[CSVTransaction], reimbursement: bool) -> bool:
    """Walk the response message set."""
    
    Success: bool = True
    if respMsgSet.responseList is None:
        click.echo("Warning: QuickBooks returned no response list; check QuickBooks before deleting the input file or retrying.", err=True)
        return True

    by_line = {str(trans.line): trans for trans in transactions}
    for resp in respMsgSet.responseList:
        request_id = str(resp.RequestID)
        trans = by_line.get(request_id)
        description = DescribeTransaction(trans, reimbursement) if trans else f"QuickBooks request {request_id!r} (CSV line unavailable)"
        with TransactionContext(trans, reimbursement) if trans else nullcontext():
            if resp.StatusCode >0:
                Error(f"{description}: QuickBooks code {resp.StatusCode}, severity {resp.StatusSeverity}, message: {resp.StatusMessage}")
                Success = False
            if resp.StatusCode >= 0 and resp.Detail is not None:
                respType = int(resp.Type.GetValue())
                if respType == qb.ENResponseType.rtDepositAddRs:
                    depositRet: qb.IDepositRet = qb.IDepositRet(resp.Detail)
                    WalkDepositRet(depositRet, resp.StatusCode, resp.StatusSeverity, resp.StatusMessage, description)
                elif respType == qb.ENResponseType.rtCheckAddRs:
                    checkRet: qb.ICheckRet = qb.ICheckRet(resp.Detail)
                    WalkCheckRet(checkRet, resp.StatusCode, resp.StatusSeverity, resp.StatusMessage, description)
                elif respType == qb.ENResponseType.rtBillAddRs:
                    billRet: qb.IBillRet = qb.IBillRet(resp.Detail)
                    WalkBillRet(billRet, resp.StatusCode, resp.StatusSeverity, resp.StatusMessage, description)
                else:
                    Error(f"{description}: unknown response type {qb.ENResponseType(respType).name}")
                    Success = False
    return Success

def WalkBillRet(billRet: qb.IBillRet, statusCode: int, statusSeverity: str, statusMessage: str, description: str) -> None:
    """Walk the bill return."""
    if billRet is None:
        return

    # Get value of TxnDate
    txnDate = billRet.TxnDate.GetValue()
    txnToAccount = billRet.VendorRef.FullName.GetValue()
    txnMemo = billRet.Memo.GetValue() if billRet.Memo is not None else ""
    txnTotal = billRet.AmountDue.GetValue()

    if statusCode == 0:
        click.echo(f"Created bill from {txnToAccount} for {locale.currency(txnTotal, grouping=True)}")
    else:
        if billRet.ExpenseLineRetList is not None:
            expenseLineRetList = qb.IExpenseLineRetList(billRet.ExpenseLineRetList)
            for expenseLineRet in expenseLineRetList:
                lineAccount = ""
                if expenseLineRet.AccountRef is not None:
                    accountRef = expenseLineRet.AccountRef
                    lineAccount = accountRef.FullName.GetValue()
                lineMemo = expenseLineRet.Memo.GetValue()
                lineAmount = expenseLineRet.Amount.GetValue()
                Error(
                    f"{description}: error creating Bill {txnDate} {txnToAccount} {txnMemo} {locale.currency(txnTotal, grouping=True)} {lineAccount} "
                    f"{lineMemo} {locale.currency(lineAmount, grouping=True)}"
                )


def WalkDepositRet(depositRet: qb.IDepositRet, statusCode: int, statusSeverity: str, statusMessage: str, description: str) -> None:
    """Walk the deposit return."""
    if depositRet is None:
        return

    # Get value of TxnDate
    txnDate = depositRet.TxnDate.GetValue()
    txnToAccount = depositRet.DepositToAccountRef.FullName.GetValue()
    txnMemo = depositRet.Memo.GetValue() if depositRet.Memo is not None else ""
    txnTotal = depositRet.DepositTotal.GetValue()

    if statusCode == 0:
        click.echo(f"Created deposit to {txnToAccount} for {locale.currency(txnTotal, grouping=True)}")
    else:
        if depositRet.depositLineRetList is not None:
            for depositLineRet in depositRet.depositLineRetList:
                lineAccount = ""
                if depositLineRet.AccountRef is not None:
                    accountRef = depositLineRet.AccountRef
                    lineAccount = accountRef.FullName.GetValue()
                lineMemo = depositLineRet.Memo.GetValue()
                lineAmount = depositLineRet.Amount.GetValue()
                Error(
                    f"{description}: error creating Deposit {txnDate} {txnToAccount} {txnMemo} {locale.currency(txnTotal, grouping=True)} {lineAccount} "
                    f"{lineMemo} {locale.currency(lineAmount, grouping=True)}"
                )


def WalkCheckRet(checkRet: qb.ICheckRet, statusCode: int, statusSeverity: str, statusMessage: str, description: str) -> None:
    """Walk the check return."""
    if checkRet is None:
        return

    # Get value of TxnDate
    txnDate = checkRet.TxnDate.GetValue()
    txnToAccount = checkRet.AccountRef.FullName.GetValue()
    txnMemo = checkRet.Memo.GetValue() if checkRet.Memo is not None else ""
    txnTotal = checkRet.Amount.GetValue()
    txnRefNumber = checkRet.RefNumber.GetValue()
    txnPayee = checkRet.PayeeEntityRef.FullName.GetValue()

    if statusCode == 0:
        click.echo(f"Created cheque Number {txnRefNumber} to {txnPayee} for {locale.currency(txnTotal, grouping=True)}")
    else:
        if checkRet.ExpenseLineRetList is not None:
            expenseLineRetList = qb.IExpenseLineRetList(checkRet.ExpenseLineRetList)
            for expenseLineRet in expenseLineRetList:
                lineAccount = ""
                if expenseLineRet.AccountRef is not None:
                    accountRef = expenseLineRet.AccountRef
                    lineAccount = accountRef.FullName.GetValue()
                lineMemo = expenseLineRet.Memo.GetValue()
                lineAmount = expenseLineRet.Amount.GetValue()
                Error(
                    f"{description}: error creating Cheque {txnDate} {txnToAccount} {txnMemo} {locale.currency(txnTotal,    grouping=True)} {lineAccount} "
                    f"{lineMemo} {locale.currency(lineAmount, grouping=True)}"
                )


def ProcessTransactions(
    sessionManager: qb.IQBSessionManager,
    transactions: list[dict],
    maxSplits: int | None,
) -> tuple[int, qb.IMsgSetResponse]:

    """Process the transaction data."""
    requestMsgSet = sessionManager.CreateMsgSetRequest("CA", 16, 0)
    requestMsgSet.Attributes.OnError = qb.constants.roeContinue

    count = 0
    for trans in transactions:
        with TransactionContext(trans, False):
            trnsDate = ParseDate(trans, "transaction date", "%Y-%m-%d %H:%M:%S.%f%z")
            trnsMerch = trans["accounting vendor name"]
            trnsTotal = ParseNumber(trans, "transaction subtotal dollars")
            trnsGlcode = trans["gl code id"]
            trnsTax = ParseNumber(trans, "transaction tax dollars")
            trnsDesc = trans["description"]

            lineItems = []
            # if the file has any transactions with splits...
            if (not maxSplits) or trnsGlcode > "":
                # if this particular transaction has no splits
                lineItems.append({
                            'description': trnsDesc,
                            'total': trnsTotal,
                            'tax': trnsTax,
                            'glcode': trnsGlcode
                        })
            else:
                # if this particular transaction has splits
                for item in range(1, maxSplits + 1):
                    # is there another split
                    if trans.get(f"line item {item} gl code id", "") > "":
                        # Find corresponding fields for this line item
                        splitDesc = trans.get(f"line item {item} description", "")
                        splitTotal = ParseNumber(trans, f"line item {item} amount")
                        splitTax = ParseNumber(trans, f"line item {item} tax amount")
                        splitGLCode = trans.get(f"line item {item} gl code id", "")

                        lineItems.append({
                            'description': splitDesc,
                            'total': splitTotal,
                            'tax': splitTax,
                            'glcode': splitGLCode
                        })

            if not lineItems:
                Error(f"{DescribeTransaction(trans, False)}: transaction has no detectable amounts or splits.")
                continue

            # if this is a deposit
            if trnsTotal < 0:
                # trnsType = "DEPOSIT"
                depAddRq = qb.IDepositAdd(requestMsgSet.AppendDepositAddRq())
                depAddRq.DepositToAccountRef.FullName.SetValue("Float Financial")
                depAddRq.TxnDate.SetValue(trnsDate)
                depAddRq.Memo.SetValue(trnsDesc)
                depLineAddRq: qb.IDepositLineAdd = depAddRq.DepositLineAddList.Append()
                depositInfo = depLineAddRq.ORDepositLineAdd.DepositInfo
                depositInfo.AccountRef.FullName.SetValue(trnsGlcode)
                depositInfo.Amount.SetValue(-1 * trnsTotal)
            else:
                # trnsType = "CHEQUE"
                chkAddRq = qb.ICheckAdd(requestMsgSet.AppendCheckAddRq())
                chkAddRq.AccountRef.FullName.SetValue("Float Financial")
                chkAddRq.IsToBePrinted.SetValue(False)
                chkAddRq.TxnDate.SetValue(trnsDate)
                chkAddRq.PayeeEntityRef.FullName.SetValue(trnsMerch)
                chkAddRq.Memo.SetValue(trnsDesc)

                for item in lineItems:
                    expAdd: qb.IExpenseLineAdd = chkAddRq.ExpenseLineAddList.Append()
                    expAdd.AccountRef.FullName.SetValue(item['glcode'])
                    expAdd.Amount.SetValue(item['total'])
                    expAdd.Memo.SetValue(item['description'])

                if trnsTax != 0:
                    expAddT: qb.IExpenseLineAdd = chkAddRq.ExpenseLineAddList.Append()
                    expAddT.AccountRef.FullName.SetValue("GST Accounts Receivable")
                    expAddT.Amount.SetValue(trnsTax)
                    expAddT.Memo.SetValue("Half of the GST")

            qb.IRequestList(requestMsgSet.RequestList).GetAt(count).SetRequestIDString(str(trans.line))
            count += 1

    click.echo(f"Submitting {count} transaction(s) to QuickBooks...")
    try:
        respMsgSet = qb.IMsgSetResponse(sessionManager.DoRequests(requestMsgSet))
    except Exception as e:
        raise RuntimeError(f"QuickBooks submission failed: {e}. Some transactions may already have been imported; check QuickBooks before retrying.") from e

    return count, respMsgSet

def ProcessReimbursements(
    sessionManager: qb.IQBSessionManager,
    transactions: list[dict],
) -> tuple[int, qb.IMsgSetResponse]:
    """Process the transaction data."""
    requestMsgSet = sessionManager.CreateMsgSetRequest("CA", 16, 0)
    requestMsgSet.Attributes.OnError = qb.constants.roeContinue

    count = 0
    for trans in transactions:
        with TransactionContext(trans, True):
            trnsDate = ParseDate(trans, "expense date", "%d/%m/%Y")

            trnsDesc = trans["description"].strip()
            trnsMerch = trans["requester"]
            trnsGlcode = trans["gl code id"]

            try:
                trnsAmount = ParseNumber(trans, "total")
                trnsSubtotal = ParseNumber(trans, "subtotal")
                trnsTax = ParseNumber(trans, "tax")
            except ValueError as e:
                Error(f"{DescribeTransaction(trans, True)}: {e}; transaction skipped.")
                continue

            # trnsType = "BILL"
            billAddRq = qb.IBillAdd(requestMsgSet.AppendBillAddRq())
            billAddRq.APAccountRef.FullName.SetValue("Accounts Payable")
            billAddRq.TxnDate.SetValue(trnsDate)
            billAddRq.VendorRef.FullName.SetValue(trnsMerch)
            billAddRq.Memo.SetValue(trnsDesc)

            expAdd: qb.IExpenseLineAdd = billAddRq.ExpenseLineAddList.Append()
            expAdd.AccountRef.FullName.SetValue(trnsGlcode)
            expAdd.Amount.SetValue(trnsSubtotal)
            expAdd.Memo.SetValue(trnsDesc)
            if trnsTax != 0:
                expAddT: qb.IExpenseLineAdd = billAddRq.ExpenseLineAddList.Append()
                expAddT.AccountRef.FullName.SetValue("GST Accounts Receivable")
                expAddT.Amount.SetValue(trnsTax)
                expAddT.Memo.SetValue("Half of the GST")

            qb.IRequestList(requestMsgSet.RequestList).GetAt(count).SetRequestIDString(str(trans.line))
            count += 1

    click.echo(f"Submitting {count} reimbursement(s) to QuickBooks...")
    try:
        respMsgSet = qb.IMsgSetResponse(sessionManager.DoRequests(requestMsgSet))
    except Exception as e:
        raise RuntimeError(f"QuickBooks submission failed: {e}. Some reimbursements may already have been imported; check QuickBooks before retrying.") from e

    return count, respMsgSet


def ProcessFile(inputFileName):
    """Main processing function that handles the CSV import to QB"""
    count = 0
    inputFilePath = Path(inputFileName)
    submitted = False

    try:
        click.echo(f"Reading CSV: {inputFileName}")
        with open(inputFilePath, "r", encoding="utf-8-sig", newline="") as inputFile:
            csvReader = csv.DictReader(inputFile)

            transactions = []
            try:
                for row in csvReader:
                    line = csvReader.line_num
                    if None in row:
                        transaction = CSVTransaction(KeysLower({k: v for k, v in row.items() if k is not None}), line)
                        description = DescribeTransaction(transaction, "report name" in transaction)
                        raise ValueError(f"{description}: row has more fields than the header: {row[None]!r}")
                    transactions.append(CSVTransaction(KeysLower(row), line))
            except csv.Error as e:
                raise ValueError(f"CSV format error at line {csvReader.reader.line_num}: {e}") from e

        if not transactions:
            Error("No transactions found in CSV")
            return
        click.echo(f"Read {len(transactions)} CSV row(s). Checking required columns...")

        if "report name" in transactions[0]:
            # this must be a reimbursement file
            reimbursement = True
            maxSplits = None
        else:
            # this must be a standard transactions file
            reimbursement = False
            firstLine = transactions[0]
            pattern = r"^line item (\d+)"
            splits = [int(match.group(1)) for key in firstLine if (match := re.match(pattern, key))]
            maxSplits = max(splits) if splits else None

        # Verify CSV has all required keys
        if not VerifyCSVKeys(transactions, reimbursement, maxSplits):
            return

        with qb.IQBSessionManager() as sessionManager:
            if not PreCheck(sessionManager, transactions, reimbursement, maxSplits):
                click.echo("Pre-check failed; no transactions were submitted.", err=True)
                return

            click.echo("Pre-check passed. Preparing transactions...")
            if reimbursement:
                count, respMsgSet = ProcessReimbursements(
                    sessionManager, transactions
                )
            else:
                count, respMsgSet = ProcessTransactions(
                    sessionManager, transactions, maxSplits
                )
            submitted = True

        # if the response indicates success, prompt the user to delete input file
        if count < len(transactions):
            click.echo(f"{len(transactions) - count} CSV row(s) were skipped; see errors above.", err=True)
        click.echo("Checking QuickBooks responses...")
        if WalkRs(respMsgSet, transactions, reimbursement):
            click.echo(f"Processing finished, sent {count} transactions from {inputFileName} to QuickBooks.")

            if click.confirm("Would you like to delete the input file?"):
                try:
                    os.remove(inputFilePath) # delete the input file
                except OSError as e:
                    Error(f"Import completed, but the input file could not be deleted: {e}")
                else:
                    click.echo("Input file deleted.")
        else:
            click.echo("Failed to import transactions to QuickBooks", err=True)
            
    except Exception as e:
        if submitted:
            Error(f"QuickBooks was sent the transactions, but a later step failed: {e}. Check QuickBooks before retrying.")
        else:
            Error(f"Failed to process {inputFileName}: {e}")

@click.command()
@click.argument('input_file', type=click.Path(exists=True, dir_okay=False), required=False)
@click.option('--debug/--no-debug', default=False, help='Enable debug mode with full traceback')
def main(input_file, debug):
    """Import Float CSV file to QuickBooks.
    
    INPUT_FILE: Path to the CSV file to process
    """
    if not input_file:
        input_file = click.prompt('Please enter the path to your Float CSV file', type=str).strip().strip('"')
        if not os.path.exists(input_file):
            Error(f"Error: File '{input_file}' does not exist.")
            click.prompt('Press Enter to exit', default='', show_default=False)
            sys.exit(1)

    try:
        locale.setlocale(locale.LC_ALL, 'en_CA')
        ProcessFile(input_file)
        click.prompt('Press Enter to exit', default='', show_default=False)
    except Exception as e:
        Error(f"Error: {str(e)}")
        click.prompt('Press Enter to exit', default='', show_default=False)
        sys.exit(1)


if __name__ == '__main__':
    main()