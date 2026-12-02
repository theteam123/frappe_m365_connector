# Copyright (c) 2026, Team Group Pty Ltd and contributors
# For license information, please see license.txt

from unittest import TestCase
from unittest.mock import Mock, patch

import frappe

from m365email.m365email.email_queue_override import M365EmailQueue


class TestQueueDocumentGuard(TestCase):
	def testHostRefusalPreventsGraphAndSmtpTransport(self) -> None:
		for graph in (True, False):
			queue = object.__new__(M365EmailQueue)
			queue.m365_send = graph
			queue.name = "QA-mail"
			with patch("frappe.get_hooks", return_value=["host.guard"]), patch(
				"frappe.get_attr", return_value=Mock(side_effect=frappe.ValidationError)
			), patch("m365email.m365email.send.send_via_m365") as sendGraph, patch(
				"frappe.email.doctype.email_queue.email_queue.EmailQueue.send"
			) as sendSmtp:
				with self.assertRaises(frappe.ValidationError):
					queue.send(force_send=True)
				sendGraph.assert_not_called()
				sendSmtp.assert_not_called()


	def testUnrelatedQueueKeepsTheExistingSmtpPath(self) -> None:
		queue = object.__new__(M365EmailQueue)
		queue.m365_send = False
		queue.flags = frappe._dict()
		with patch("frappe.get_hooks", return_value=[]), patch(
			"frappe.email.doctype.email_queue.email_queue.EmailQueue.send"
		) as sendSmtp:
			queue.send(force_send=True)
		sendSmtp.assert_called_once_with(smtp_server_instance=None, force_send=True)


	def testGraphGuardRunsAtMimeBoundaryIncludingDirectProcessing(self) -> None:
		from m365email.m365email.send import build_mime_for_recipient

		context = Mock()
		with patch(
			"m365email.m365email.email_queue_override.RunQueueDocumentGuards",
			side_effect=frappe.ValidationError,
		):
			with self.assertRaises(frappe.ValidationError):
				build_mime_for_recipient(context, "qa@example.invalid", "qa@example.invalid")
		context.build_message.assert_not_called()


	def testSmtpTransportGuardKeepsTheSuppliedSession(self) -> None:
		from m365email.m365email.email_queue_override import SendWithDocumentGuards

		server = Mock()
		queue = Mock(flags=frappe._dict(document_guard_smtp_server=server))
		queue.get_email_account.return_value.service = "SMTP"
		with patch("frappe.in_test", False, create=True), patch(
			"m365email.m365email.email_queue_override.RunQueueDocumentGuards"
		) as guard:
			SendWithDocumentGuards(queue, "sender@example.invalid", "qa@example.invalid", b"MIME")
		guard.assert_called_once_with(queue)
		server.session.sendmail.assert_called_once_with(
			from_addr="sender@example.invalid", to_addrs="qa@example.invalid", msg=b"MIME"
		)


	def testSmtpTransportStopsAfterCoreStatusCommitIfDocumentChanged(self) -> None:
		from m365email.m365email.email_queue_override import SendWithDocumentGuards

		queue = Mock()
		with patch(
			"m365email.m365email.email_queue_override.RunQueueDocumentGuards",
			side_effect=frappe.ValidationError,
		):
			with self.assertRaises(frappe.ValidationError):
				SendWithDocumentGuards(queue, "sender@example.invalid", "qa@example.invalid", b"MIME")
		queue.get_email_account.assert_not_called()


	def testFrappeMailTransportKeepsNativeParameters(self) -> None:
		from m365email.m365email.email_queue_override import SendWithDocumentGuards

		client = Mock()
		queue = Mock(flags=frappe._dict(document_guard_mail_client=client))
		queue.reference_doctype = "Newsletter"
		queue.get_email_account.return_value.service = "Frappe Mail"
		with patch("frappe.in_test", False, create=True), patch(
			"m365email.m365email.email_queue_override.RunQueueDocumentGuards"
		):
			SendWithDocumentGuards(queue, "sender@example.invalid", "qa@example.invalid", b"MIME")
		client.send_raw.assert_called_once_with(
			sender="sender@example.invalid", recipients="qa@example.invalid", message=b"MIME",
			is_newsletter=True,
		)
