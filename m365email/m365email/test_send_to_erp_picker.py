"""The Send to ERP picker preserves useful targets and searches sender addresses."""

import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from m365email.m365email import send_to_erp


class TestSendToErpPicker(unittest.TestCase):
	def test_picker_omits_contact_and_labels_suppliers(self) -> None:
		fakeFrappe = MagicMock()
		fakeFrappe.db.exists.return_value = True
		fakeFrappe.has_permission.return_value = True
		with patch.object(send_to_erp, "frappe", fakeFrappe), \
			patch.object(send_to_erp, "_", side_effect=lambda value: value):
			types = send_to_erp.GetPickableDoctypes()
		labels = {item["doctype"]: item["label"] for item in types}
		self.assertNotIn("Contact", labels)
		self.assertEqual(labels["Supplier Organisation"], "Supplier")
		self.assertEqual(labels["Client Organisation"], "Client")
		self.assertNotIn("Supplier", labels)


	def test_legacy_supplier_is_available_without_organisation(self) -> None:
		fakeFrappe = MagicMock()
		fakeFrappe.db.exists.side_effect = lambda doctype, name: name != "Organisation"
		fakeFrappe.has_permission.return_value = True
		with patch.object(send_to_erp, "frappe", fakeFrappe), \
			patch.object(send_to_erp, "_", side_effect=lambda value: value):
			types = send_to_erp.GetPickableDoctypes()
		self.assertIn("Supplier", {item["doctype"] for item in types})


	def test_employee_search_includes_both_email_addresses(self) -> None:
		meta = MagicMock()
		meta.has_field.return_value = True
		with patch.object(send_to_erp.frappe, "has_permission", return_value=True), \
			patch.object(send_to_erp.frappe, "get_meta", return_value=meta), \
			patch.object(send_to_erp, "_GetTitleField", return_value="full_name"), \
			patch.object(send_to_erp, "_GetSecondaryField", return_value="work_email_address"), \
			patch.object(send_to_erp.frappe, "get_list", return_value=[]) as getList:
			send_to_erp.SearchTargets("Employee", "person@example.com")
		filters = getList.call_args.kwargs["or_filters"]
		self.assertIn("work_email_address", filters)
		self.assertIn("personal_email_address", filters)


	def test_supplier_search_can_find_readable_contact_company(self) -> None:
		meta = MagicMock()
		meta.has_field.return_value = True
		with patch.object(send_to_erp.frappe, "has_permission", return_value=True), \
			patch.object(send_to_erp.frappe, "get_meta", return_value=meta), \
			patch.object(send_to_erp, "_GetTitleField", return_value="organisation_name"), \
			patch.object(send_to_erp, "_GetSecondaryField", return_value="email_address"), \
			patch.object(send_to_erp.frappe, "get_list", return_value=[]), \
			patch.object(send_to_erp.people, "FindContactForEmail", return_value="contact"), \
			patch.object(send_to_erp.people, "GuessSupplier", return_value={"value": "org", "label": "Acme"}):
			rows = send_to_erp.SearchTargets("Supplier Organisation", "person@example.com")
		self.assertEqual(rows[0]["value"], "org")


	def test_client_contact_match_requires_readable_organisation(self) -> None:
		with patch.object(send_to_erp.people, "FindContactForEmail", return_value="contact"), \
			patch.object(send_to_erp.frappe, "db", MagicMock()) as db, \
			patch.object(send_to_erp.frappe, "get_list", return_value=[]) as getList:
			db.get_value.return_value = "org"
			self.assertIsNone(send_to_erp.FindClientForSender("person@example.com"))
			self.assertEqual(getList.call_args.kwargs["filters"], {"name": "org", "client": 1})


	def test_client_contact_match_returns_readable_client(self) -> None:
		row = SimpleNamespace(name="org", organisation_name="Acme")
		with patch.object(send_to_erp.people, "FindContactForEmail", return_value="contact"), \
			patch.object(send_to_erp.frappe, "db", MagicMock()) as db, \
			patch.object(send_to_erp.frappe, "get_list", return_value=[row]):
			db.get_value.return_value = "org"
			result = send_to_erp.FindClientForSender("person@example.com")
		self.assertEqual(result, {"value": "org", "label": "Acme"})
