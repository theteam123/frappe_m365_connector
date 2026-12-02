# Copyright (c) 2025, TierneyMorris Pty Ltd and contributors
# For license information, please see license.txt

from typing import Any

import frappe
from frappe.email.doctype.email_queue.email_queue import EmailQueue


class M365EmailQueue(EmailQueue):
	"""
	Override Email Queue to send M365-marked emails via Graph API instead of SMTP
	"""

	def send(self, smtp_server_instance=None, **kwargs):
		"""
		Override send method to send M365 emails via Graph API

		Args:
			smtp_server_instance: SMTP server instance (for non-M365 emails)
			**kwargs: Additional parameters (e.g., force_send) to support different Frappe versions
		"""
		RunQueueDocumentGuards(self)

		# Check if this email is marked for M365 sending
		if getattr(self, 'm365_send', 0) == 1:
			print(f"M365 Email: Sending '{self.name}' via M365 Graph API")

			# Import here to avoid circular imports
			from m365email.m365email.send import send_via_m365

			# Update status to Sending
			self.db_set("status", "Sending")
			frappe.db.commit()

			# Try to send via M365
			try:
				if send_via_m365(self):
					self.db_set("status", "Sent")
					print(f"M365 Email: Successfully sent '{self.name}'")
				else:
					self.db_set("status", "Error")
					self.db_set("error", "Failed to send via M365")
					print(f"M365 Email: Failed to send '{self.name}'")
			except Exception as e:
				self.db_set("status", "Error")
				self.db_set("error", str(e))
				frappe.log_error(
					title=f"M365 Email Send Error: {self.name}",
					message=str(e)
				)
				print(f"M365 Email: Exception while sending '{self.name}': {str(e)}")

			frappe.db.commit()
			return

		# For non-M365 emails, use standard SMTP sending
		# NOTE: Preserve core's supplied connections for the per-recipient transport hook.
		self.flags.document_guard_smtp_server = smtp_server_instance
		self.flags.document_guard_mail_client = kwargs.get("frappe_mail_client")
		try:
			super().send(smtp_server_instance=smtp_server_instance, **kwargs)
		finally:
			self.flags.pop("document_guard_smtp_server", None)
			self.flags.pop("document_guard_mail_client", None)




def RunQueueDocumentGuards(queue: Any) -> None:
	for method in frappe.get_hooks("email_queue_before_send"):
		frappe.get_attr(method)(queue)



def SendWithDocumentGuards(queue: Any, sender: str, recipient: str, message: bytes) -> None:
	"""Core's per-recipient transport hook, after its status commit and MIME assembly."""
	RunQueueDocumentGuards(queue)
	if frappe.in_test and not frappe.flags.testing_email:
		return
	account = queue.get_email_account(raise_error=True)
	if account.service == "Frappe Mail":
		client = queue.flags.get("document_guard_mail_client") or account.get_frappe_mail_client()
		client.send_raw(
			sender=sender, recipients=recipient, message=message,
			is_newsletter=queue.reference_doctype == "Newsletter",
		)
		return
	server = queue.flags.get("document_guard_smtp_server") or account.get_smtp_server()
	server.session.sendmail(from_addr=sender, to_addrs=recipient, msg=message.decode("utf-8").encode())
