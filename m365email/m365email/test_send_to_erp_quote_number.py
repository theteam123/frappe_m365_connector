# Copyright (c) 2026, TierneyMorris Pty Ltd and contributors
# For license information, please see license.txt

"""Unit tests for the supplier quote number on the add-in's "Create supplier quote".

Paul, 2026-12-02: the number is no longer typed by hand. It is read from the email (subject,
quote PDF, then body), a quote email is recognised, and the number the person did type reaches
ERP even when the create runs through the once-per-email guard. The permission check and the
ERP app's module are patched, so these run without a site. Run them directly:

    cd sites && ../env/bin/python -m unittest m365email.m365email.test_send_to_erp_quote_number
"""

import sys
import unittest
from unittest.mock import MagicMock, patch

from m365email.m365email import send_to_erp as filing
from m365email.m365email import send_to_erp_procurement as procurement
from m365email.m365email import send_to_erp_quote_detect as quote_detect

ERP_MODULE = "erp.procurement.doctype.supplier_quote.from_email"
SENDER = {
	"name": "A", "email": "a@x.com", "body_html": "", "sent_date": "2026-12-02T01:00:00Z",
	"contact": "", "subject": "Quotation No. MBL105263",
}
PDF_TEXT = "MIW Electrical Wholesalers\nQUOTATION\nQuote No: MBL105263\nQuote Date: 01/12/2026"


class TestReadQuoteNumber(unittest.TestCase):
	def test_labelledNumbersAreRead(self) -> None:
		cases = {
			"Quotation No. MBL105263": "MBL105263",
			"Quote Number: Q-1234": "Q-1234",
			"RE: Qte# 5521 cable tray": "5521",
			"Quote 12345 for the shutdown": "12345",
			"Quote No\nAB/778": "AB/778",
		}
		for text, expected in cases.items():
			self.assertEqual(quote_detect.ReadQuoteNumber(text, "", []), expected, text)


	def test_wordsDatesAndOurOwnNumbersAreNotQuoteNumbers(self) -> None:
		for text in [
			"Quote for the job",
			"Quotation Date: 01/12/2026",
			"Quote valid until 31/12/2026",
			"Quote for PORD-2026-0412",
			"Quote 3269-SUB-005_0",
		]:
			self.assertEqual(quote_detect.ReadQuoteNumber(text, "", []), "", text)


	def test_pdfIsReadBeforeTheBody(self) -> None:
		number = quote_detect.ReadQuoteNumber("Your quote", "please quote 999111", [PDF_TEXT])
		self.assertEqual(number, "MBL105263")


	def test_twoDifferentNumbersInOneTextFillNothing(self) -> None:
		self.assertEqual(quote_detect.ReadQuoteNumber("Quote 1111 and quote 2222", "", []), "")


	def test_aRepeatedNumberIsNotAmbiguous(self) -> None:
		text = PDF_TEXT + "\nPage 2\nQuote No: MBL105263"
		self.assertEqual(quote_detect.ReadQuoteNumber("", "", [text]), "MBL105263")


	def test_aLongRunOfSpacesStaysFast(self) -> None:
		self.assertEqual(quote_detect.ReadQuoteNumber("quote" + " " * 100000, "", []), "")


class TestLooksLikeQuote(unittest.TestCase):
	def test_quoteSubjectOrQuotePdf(self) -> None:
		self.assertTrue(quote_detect.LooksLikeQuote("Quotation MBL105263", []))
		self.assertTrue(quote_detect.LooksLikeQuote("Pricing as requested", [PDF_TEXT]))


	def test_otherSupplierDocumentsAreNot(self) -> None:
		self.assertFalse(quote_detect.LooksLikeQuote("Tax Invoice for quote 1234", [PDF_TEXT]))
		self.assertFalse(quote_detect.LooksLikeQuote("Purchase Order PORD-2026-0412", []))
		self.assertFalse(quote_detect.LooksLikeQuote("Lunch on Friday", []))


	def test_quoteMentionedOnlyDeepInAPdfDoesNotCount(self) -> None:
		smallPrint = "Tax Invoice\n" + "x" * quote_detect.PDF_HEADING_CHARS + " as per quote"
		self.assertFalse(quote_detect.LooksLikeQuote("Documents", [smallPrint]))


def RaiseValidationError(message: str, *args: object, **kwargs: object) -> None:
	"""Stands in for frappe.throw, which needs a loaded site to show its message."""
	raise procurement.frappe.ValidationError(message)


class TestCreateUsesTheQuoteNumber(unittest.TestCase):
	def CreateWith(self, typedNumber: str) -> MagicMock:
		fakeModule = MagicMock()
		fakeModule.ResolveQuoteSupplier.return_value = {"organisation": "SUP-1"}
		people = procurement.people
		with patch.dict(sys.modules, {ERP_MODULE: fakeModule}), patch.object(
			procurement.frappe, "has_permission", return_value=True
		), patch.object(
			procurement.frappe, "throw", side_effect=RaiseValidationError
		), patch.object(
			people, "ResolveChosenContact", return_value="CON-1"
		), patch.object(people, "AssertNotColleague"), patch.object(
			procurement, "ReadEmailTexts", return_value=(SENDER["subject"], "", [])
		), patch.object(procurement, "BuildSupplierNote", return_value=""), patch.object(
			procurement.filing, "_ParseEmailDate"
		):
			procurement.CreateSupplierQuoteFromEmail(
				"JOB-1", "SUP-1", SENDER, [], None, typedNumber
			)
		return fakeModule.CreateDraftQuoteFromEmail


	def test_typedNumberWins(self) -> None:
		create = self.CreateWith("TYPED-1")
		self.assertEqual(create.call_args.kwargs["supplierQuoteNumber"], "TYPED-1")


	def test_blankNumberIsReadFromTheEmail(self) -> None:
		for blank in ["", "   ", None]:
			create = self.CreateWith(blank)
			self.assertEqual(create.call_args.kwargs["supplierQuoteNumber"], "MBL105263")


class TestOncePerEmailKeepsTheNumber(unittest.TestCase):
	def test_numberSurvivesTheOncePerEmailGuard(self) -> None:
		"""The add-in always sends a message id, so every create goes through RunOncePerEmail.

		It used to call FileEmailToRecord again without the quote number, so a typed number was
		dropped and the create was refused (Paul, 2026-12-02).
		"""
		original = filing.FileEmailToRecord

		def RunNow(key: str, messageID: str, action: object) -> dict:
			return action()

		with patch.object(filing, "_GuardPickableDoctype"), patch.object(
			filing, "RunOncePerEmail", side_effect=RunNow
		), patch.object(filing, "FileEmailToRecord", return_value={}) as inner:
			original(
				"Supplier Quote", "", "Quote", "a@x.com", "", "", "", 1, "", 1, "", "", "[]",
				"JOB-1", "", "MSG-1", "", "", "", "MBL105263",
			)
		self.assertEqual(inner.call_args.args[-1], "MBL105263")


if __name__ == "__main__":
	unittest.main()
