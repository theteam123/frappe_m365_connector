"""Send to ERP: tell a supplier's quote email apart, and read the supplier's quote number.

Paul, 2026-12-02: the person filing a quote should not have to type the supplier's quote number,
and an email that is plainly a supplier quote should open with "Supplier Quote" already chosen.

A simple read, no AI, in the same spirit as the invoice reader in erp
(purchase_invoice.from_email): a number is taken only where a quote label sits right before it,
and two different numbers in the deciding text means nothing is filled in.

Pure functions only (no database, no site), so the tests run without a bench. Every input is
untrusted email text: patterns are fixed, every gap is a bounded run (never ``\\s*`` beside
another run), and reading stops as soon as the answer is decided.
"""

import re

MAX_QUOTE_NUMBER_LENGTH = 30
# NOTE: Two different values already make a source ambiguous, so reading stops there.
AMBIGUOUS_VALUE_COUNT = 2
# NOTE: A quote PDF says so in its heading. Only the start of each PDF is checked, so a quote
#       mentioned in an invoice's small print does not count.
PDF_HEADING_CHARS = 1500

# NOTE: "Quotation No. MBL105263", "Quote Number: Q-1234", "Qte# 5521", "Quote 12345". The label
#       word after "quote" is optional, so the captured token must contain a digit: "Quote valid
#       until", "Quotation Date" and "Quote for the job" read nothing. The digit is required by a
#       lookahead, not only checked afterwards, so a heading such as "QUOTATION" followed by
#       "Quote No: 123" on the next line does not swallow the second label and miss the number.
QUOTE_NUMBER_PATTERN = re.compile(
	r"\b(?:quotation|quote|qte|qtn)[ \t]{0,3}"
	+ r"(?:no\.?|number|num\.?|nbr|ref(?:erence)?\.?|id|#)?[\s:#.\-]{0,6}"
	+ rf"(?=[A-Z0-9/\-]{{0,{MAX_QUOTE_NUMBER_LENGTH - 1}}}\d)"
	+ rf"([A-Z0-9][A-Z0-9/\-]{{0,{MAX_QUOTE_NUMBER_LENGTH - 1}}})",
	re.IGNORECASE,
)
DIGIT_PATTERN = re.compile(r"\d")
DATE_LIKE_PATTERN = re.compile(r"^\d{1,4}[/.\-]\d{1,2}[/.\-]\d{1,4}$")
# NOTE: Our own numbers, which a supplier quotes back to us: never their quote number.
OWN_NUMBER_PATTERN = re.compile(r"(?:^|-)(?:PORD|SUB|ACC)(?:-|$)|^\d{4}-", re.IGNORECASE)

QUOTE_WORD_PATTERN = re.compile(r"\b(?:quotation|quote|quoted|qte|qtn)\b", re.IGNORECASE)
# NOTE: These subjects are some other supplier document, even when they mention a quote
#       ("Invoice for quote 1234").
NOT_A_QUOTE_PATTERN = re.compile(
	r"\b(?:invoice|remittance|statement|credit[ \t]{1,3}note|purchase[ \t]{1,3}order"
	+ r"|order[ \t]{1,3}confirmation|delivery|despatch|dispatch)\b",
	re.IGNORECASE,
)



def ReadQuoteNumbers(text: str) -> list[str]:
	"""Distinct supplier quote numbers labelled in the text, at most two."""
	numbers = []
	for match in QUOTE_NUMBER_PATTERN.finditer(text or ""):
		number = match.group(1).strip("-/").upper()
		if not IsPlausibleQuoteNumber(number):
			continue
		if number in numbers:
			continue
		numbers.append(number)
		if len(numbers) >= AMBIGUOUS_VALUE_COUNT:
			break
	return numbers



def IsPlausibleQuoteNumber(number: str) -> bool:
	if not number or len(number) > MAX_QUOTE_NUMBER_LENGTH:
		return False
	if not DIGIT_PATTERN.search(number):
		return False
	if DATE_LIKE_PATTERN.match(number):
		return False
	return not OWN_NUMBER_PATTERN.search(number)



def ReadQuoteNumber(subject: str, bodyText: str, pdfTexts: list[str]) -> str:
	"""The supplier's quote number, or "" when none is clearly labelled.

	The subject is read first, then the quote PDFs, then the body last: the body is the noisiest
	(signatures, quoted replies), and the PDF is the quote itself.
	"""
	for sourceText in [subject] + list(pdfTexts) + [bodyText]:
		numbers = ReadQuoteNumbers(sourceText)
		if not numbers:
			continue
		# NOTE: Two different numbers in the deciding text: we cannot tell which is meant.
		return numbers[0] if len(numbers) == 1 else ""
	return ""



def LooksLikeQuote(subject: str, pdfTexts: list[str]) -> bool:
	"""True when the email is plainly a supplier's quote.

	It is one when the subject says quote, or a PDF is headed as a quote. The body is never
	enough on its own: "please quote our PO" in a signature or a reply does not make a quote.
	A subject naming another document (invoice, order, statement...) never is.
	"""
	subjectText = subject or ""
	if NOT_A_QUOTE_PATTERN.search(subjectText):
		return False
	if QUOTE_WORD_PATTERN.search(subjectText):
		return True
	return any(QUOTE_WORD_PATTERN.search((text or "")[:PDF_HEADING_CHARS]) for text in pdfTexts)
