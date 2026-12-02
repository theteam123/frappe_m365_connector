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
		with patch("frappe.get_hooks", return_value=[]), patch(
			"frappe.email.doctype.email_queue.email_queue.EmailQueue.send"
		) as sendSmtp:
			queue.send(force_send=True)
		sendSmtp.assert_called_once_with(smtp_server_instance=None, force_send=True)
