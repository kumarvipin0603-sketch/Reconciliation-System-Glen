import tempfile
import unittest
from pathlib import Path

import pandas as pd

from amazon_payment_advice import (build_advice, load_advice, with_payment_documents,
                                   payment_document_summary, DOCUMENT_GROUP, PENDING_DOCUMENT, loss_damage_receipts)


class PaymentAdviceTests(unittest.TestCase):
    def setUp(self):
        self.sales = pd.DataFrame([
            ["A", "INV-1", 1000, "Sale", "SKU1", 1],
            ["A", "INV-2", 2000, "Sale", "SKU2", 1],
            ["A", "CN-1", -1000, "Return", "SKU1", -1],
            ["B", "", 500, "Sale", "SKU1", 1],
            ["C", "INV-3", None, "Sale", "SKU1", 1],
        ], columns=["Po Number", "Invoice No", "Item Price", "Sale/Return", "SKU", "Quantity"])
        self.trans = pd.DataFrame([
            ["A", "Order", 850, "SKU1", 1],
            ["A", "Refund", -900, "SKU1", 1],
            ["A", "Order", 1700, "SKU2", 1],
            ["B", "Order", 450, "SKU1", 1],
            ["C", "Order", 250, "SKU1", 1],
            ["D", "Refund", -100, "SKU1", 1],
            ["A", "SAFE-T Claim", 400, "", None],
            ["A", "Adjustment", -25, "", None],
            ["A", "Reimbursement", 100, "", None],
            ["A", "Order", 20, "SKU1", 2],
        ], columns=["Order ID", "Type", "total", "SKU", "Quantity"])

    def test_documents_and_discrepancies(self):
        out = build_advice(self.trans, self.sales)
        self.assertEqual(len(out), len(self.trans))
        self.assertEqual(out.loc[0, "Invoice Number"], "INV-1")
        self.assertEqual(out.loc[0, "Invoice Amount"], 1000)
        self.assertEqual(out.loc[1, "CN Number"], "CN-1")
        self.assertEqual(out.loc[1, "CN Amount"], 1000)
        self.assertEqual(out.loc[2, "Invoice Number"], "INV-2")
        self.assertTrue(out.loc[3:5, "Needs Review"].all())
        self.assertIn("SAFE-T Claim Received", out.loc[6, "Discrepancy / Remarks"])
        self.assertIn("Adjustment Debit", out.loc[7, "Discrepancy / Remarks"])
        self.assertIn("Reimbursement Received", out.loc[8, "Discrepancy / Remarks"])
        self.assertTrue(out.loc[9, "Needs Review"])
        self.assertIn("Repeated document", out.loc[0, "Discrepancy / Remarks"])
        self.assertEqual(out["Advice Transaction Amount"].sum(), self.trans["total"].sum())

    def test_multiple_docs_and_related_claims(self):
        trans = self.trans.iloc[[0]].drop(columns=["SKU", "Quantity"])
        reimburse = pd.DataFrame([["A", 75, "CustomerReturn"]],
                                 columns=["Order Id", "Reimbursement Amount", "Reason"])
        payments = pd.DataFrame([["A", "Adjustment", 12, "RELEASED"]],
                                columns=["Order ID", "Type", "total", "Transaction Status"])
        out = build_advice(trans, self.sales, reimburse, payments=payments)
        self.assertEqual(out.iloc[0]["Invoice Amount"], 3000)
        self.assertIn("INV-1", out.iloc[0]["Document Amount Breakdown"])
        self.assertIn("Multiple ERP documents", out.iloc[0]["Discrepancy / Remarks"])
        self.assertEqual(out.iloc[0]["Related Claims / Adjustments"], "")
        self.assertEqual(out.iloc[0]["Advice Transaction Amount"], 850)

    def test_actual_headers_and_cross_channel_claim(self):
        order_id = "404-1234567-1234567"
        sales = pd.DataFrame([[order_id, "INV-9", 100, 118, "Sale"],
                              [order_id, "CN-9", -100, -118, "Return"]],
                             columns=["Po Number", "Invoice No", "Item Price", "Gross Amount", "Sale/Return"])
        cols = ["Order ID", "Transaction type", "Total (INR)", "Product Details", "Sale Value"]
        electronic = pd.DataFrame([[order_id, "Order Payment", 97, "Product", 117],
                                   [order_id, "Refund", -101, "Product", -117]], columns=cols)
        cod = pd.DataFrame([[order_id, "Other", 20, "SAFE-T Claim Id: test; lost package", 0],
                            [order_id, "Inventory Reimbursement", 10, "FBA Inventory Reimbursement - Damaged:Outbound", 0],
                            [order_id, "Fulfillment Fee Refund", 5, "Fulfillment Fee Refund", 0]], columns=cols)
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "sample.xlsx"
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                sales.to_excel(writer, sheet_name="Sales", index=False)
                electronic.to_excel(writer, sheet_name="Electronics-Transactions", index=False)
                cod.to_excel(writer, sheet_name="Cod-Transactions", index=False)
            out = load_advice(path, "Electronics")
            self.assertEqual(out.iloc[0]["Invoice Amount"], 118)
            self.assertEqual(out.iloc[1]["CN Amount"], 118)
            self.assertFalse(out["Needs Review"].any())
            for remarks in out["Related Claims / Adjustments"]:
                self.assertEqual(remarks, "Reimb. ₹10.00 | SAFE-T ₹20.00")
            other = load_advice(path, "COD")
            self.assertEqual(other["Advice Transaction Category"].tolist(),
                             ["SAFE-T Claim", "Reimbursement", "Fee Refund"])
            self.assertEqual(other["Advice Transaction Amount"].sum(), 35)

    def test_payment_document_grouping(self):
        order_id = "404-1234567-1234567"
        sales = pd.DataFrame([[order_id, "INV-1", 118, "Sale"]],
                             columns=["Po Number", "Invoice No", "Gross Amount", "Sale/Return"])
        transactions = pd.DataFrame([
            [order_id, "Order Payment", 100, "DOC/001", "Product"],
            [order_id, "Refund", -20, "DOC/001", "Product"],
            [order_id, "Other", 7, "DOC/002", "SAFE-T Claim Id: lost package"],
            ["---", "Debt Adjustment", -5, None, ""],
            ["---", "Unavailable balance", -3, "DOC/001", ""],
        ], columns=["Order ID", "Transaction type", "Total (INR)", "Payment Document", "Product Details"])
        out = with_payment_documents(build_advice(transactions, sales))
        self.assertEqual(len(out), 5)
        self.assertEqual(out.iloc[3][DOCUMENT_GROUP], "")
        self.assertIn("Payment Document Pending", out.iloc[3]["Discrepancy / Remarks"])
        self.assertTrue(out.iloc[3]["Needs Review"])
        self.assertEqual(out.iloc[0]["Related Claims / Adjustments"], "SAFE-T ₹7.00")
        summary = payment_document_summary(out).set_index("Payment Document")
        self.assertEqual(summary.loc["DOC/001", "Net Transaction Amount"], 77)
        self.assertEqual(summary.loc["DOC/002", "SAFE-T Claims"], 7)
        self.assertEqual(summary.loc[PENDING_DOCUMENT, "Net Transaction Amount"], -5)
        self.assertEqual(summary["Net Transaction Amount"].sum(), 79)
        self.assertEqual(summary["Transactions"].sum(), 5)
        selected = out[out[DOCUMENT_GROUP].eq("DOC/001")]
        self.assertEqual(len(selected), 3)
        self.assertEqual(payment_document_summary(selected).iloc[0]["Net Transaction Amount"], 77)
        with self.assertRaisesRegex(ValueError, "Payment Document column is missing"):
            with_payment_documents(out.drop(columns=["Payment Document"]))

    def test_loss_damage_receipts_only_and_source_overlap(self):
        order = "404-1234567-1234567"
        rows = [
            [order, "Other", 100, "Reimbursement issued for lost or damaged package"],
            [order, "Other", 20, "SAFE-T Claim ID: generic"],
            [order, "Inventory Reimbursement", 10, "FBA Inventory Reimbursement"],
            [order, "Fulfillment Fee Refund", 5, "Fulfillment Fee Refund"],
            [order, "Adjustment", 3, "General Adjustment"],
            [order, "Inventory Reimbursement", -100, "Reversed lost reimbursement"],
            [order, "Inventory Reimbursement", 7, "FBA Inventory Reimbursement"],
        ]
        columns = ["Order ID", "Transaction type", "Total (INR)", "Product Details"]
        frame = pd.DataFrame(rows, columns=columns)
        pay = pd.DataFrame([
            [order, "Reimbursements", 100, "Reimbursement issued for lost or damaged package", "Released"],
            [order, "Adjustment", 50, "FBA Inventory Reimbursement - Damaged:Outbound", "Released"],
            [order, "Adjustment", 60, "FBA Inventory Reimbursement - Damaged:Outbound", "Deferred"],
        ], columns=["Order ID", "Type", "Rece Amount", "description", "Transaction Status"])
        reimb = pd.DataFrame([[order, 7, "Damaged_Outbound"], [order, 10, "CustomerReturn"]],
                            columns=["Order Id", "Reimbursement Amount", "Reason"])
        result = loss_damage_receipts({"COD": frame}, pay, reimb)
        self.assertEqual(result[order], "Reimb. ₹157.00")

    def test_channels_and_header_preamble(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "sample.xlsx"
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                self.sales.to_excel(writer, sheet_name="Sales", index=False)
                self.trans.iloc[:2].to_excel(writer, sheet_name="Electronics-Transactions",
                                            index=False, startrow=4)
                self.trans.iloc[2:3].to_excel(writer, sheet_name="Cod-Transactions", index=False)
            electronic = load_advice(path, "Electronics")
            cod = load_advice(path, "COD")
            self.assertEqual(len(electronic), 2)
            self.assertEqual(electronic.iloc[0]["Advice Source Row"], 6)
            self.assertEqual(len(cod), 1)
            self.assertEqual(cod.iloc[0]["Invoice Number"], "INV-2")


if __name__ == "__main__":
    unittest.main()
