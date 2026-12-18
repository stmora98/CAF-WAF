"""Every collector is exercised offline, comparing serial and concurrent workbooks."""
import contextlib
from copy import deepcopy
from datetime import datetime, timezone
import hashlib
import io
import json
from pathlib import Path
import re
import sys
import threading
import unittest
from types import SimpleNamespace as NS
from unittest.mock import MagicMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "python"))
import bootstrap
with patch.object(bootstrap, "ensure_dependencies"):
    import collection_io as collection
    import phase1_discovery as discovery
    import phase2_advisor as advisor
    import phase2b_finops as finops
    import phase3_metrics as metrics
    import phase4_governance as governance
    import phase5_security as security
    import phase6_checklists as checklists
    import launch_workshop as launcher
from common import httpretry


class FrozenDateTime(datetime):
    @classmethod
    def now(cls, tz=None):
        return cls(2026, 10, 1, 12, tzinfo=timezone.utc if tz else None)


class Monitor:
    calls = []
    lock = threading.Lock()

    def __init__(self, *args, **kwargs):
        self.thread = threading.get_ident()
        self.metrics = NS(list=self.metric)
        self.diagnostic_settings = NS(list=self.diagnostics)

    def close(self):
        pass

    def metric(self, resource, **kwargs):
        assert self.thread == threading.get_ident(), "Monitor client crossed worker threads"
        name = kwargs["metricnames"]
        with self.lock:
            self.calls.append((resource, name))
        if name == "dtu_consumption_percent" and resource.endswith("1"):
            return NS(value=[])
        point = NS(average=2.0, maximum=4.0)
        return NS(value=[NS(timeseries=[NS(data=[point, point])])])

    def diagnostics(self, resource):
        assert self.thread == threading.get_ident()
        if resource.endswith("1"):
            raise ValueError("fixture diagnostics permission error")
        return [NS(workspace_id="workspace", storage_account_id=None, event_hub_authorization_rule_id=None)]


class Vault:
    def __init__(self, **kwargs):
        self.thread = threading.get_ident()

    def list_properties_of_secrets(self):
        assert self.thread == threading.get_ident()
        return iter([NS(name="secret1", enabled=True, expires_on=None),
                     NS(name="secret2", enabled=False, expires_on=None)])

    def list_properties_of_certificates(self):
        assert self.thread == threading.get_ident()
        return iter([NS(name="certificate", enabled=True, expires_on=None)])

    def close(self):
        pass


def workbook_snapshot(workbook):
    return [(sheet.title, list(sheet.values)) for sheet in workbook.worksheets]


class CollectorEquivalence(unittest.TestCase):
    def execute(self, module, workers, multi_page=True):
        queries, requests, saved = [], [], []
        lock = threading.Lock()
        subscriptions = [NS(subscription_id="sub0", display_name="First"),
                         NS(subscription_id="sub1", display_name="Second")]

        def query(credential, scope, text, *args):
            with lock:
                queries.append((tuple(scope), text))
            if text.startswith("union"):
                return [{"id": "check" + str(index), "compliant": False, "__batchIdx": index}
                        for index in map(int, re.findall(r"__batchIdx = (\d+)", text))]
            key = hashlib.sha256(text.encode()).hexdigest()[:10]
            return [
                {"id": "resource" + str(index), "name": key + str(index), "subscriptionId": "sub" + str(index),
                 "resourceGroup": "rg", "location": "eastus", "type": "fixture", "skuName": "S2",
                 "skuTier": "Standard", "workers": 1, "vmSize": "D2", "diskSizeGB": 32,
                 "subnetId": "/vnets/vnet/subnets/subnet", "publicIpId": "pip" + str(index), "lbId": "lb",
                 "compliant": False}
                for index in range(2)
            ]

        def request(method, url, headers=None, json=None, timeout=None):
            with lock:
                requests.append((method, url, deepcopy(json)))
            second = "&page=2" in url
            if "CostManagement/query" in url:
                properties = {"columns": [{"name": "Cost"}, {"name": "Currency"}],
                              "rows": [[20 if second else 10, "USD"]]}
                if not second:
                    properties["nextLink"] = url + "&page=2"
                payload = {"properties": properties}
            elif "billingAccounts?" in url:
                payload = {"value": [{"id": "/billing/account" + str(int(second)), "name": "Billing"}]}
                if not second:
                    payload["nextLink"] = url + "&page=2"
            elif "/applications?" in url:
                payload = {"value": [{"displayName": "app", "appId": "application",
                                     "passwordCredentials": [{"endDateTime": "2026-10-15T00:00:00Z"}]}]}
                if not second:
                    payload["@odata.nextLink"] = url + "&page=2"
            else:
                payload = {"value": [{"id": str(int(second)), "name": "fixture", "properties": {
                    "amount": 100, "currency": "USD", "netSavings": 10}}]}
                if not second:
                    payload["@odata.nextLink" if "graph.microsoft" in url or "securitycenter" in url
                            else "nextLink"] = url + "&page=2"
            if not multi_page:
                payload.pop("nextLink", None)
                payload.pop("@odata.nextLink", None)
                payload.get("properties", {}).pop("nextLink", None)
            return NS(status_code=200, headers={}, json=lambda: payload, raise_for_status=lambda: None)

        checklist_file = NS(name="fixture_checklist.en.json", read_text=lambda **kwargs: json.dumps({
            "metadata": {"name": "Fixture"}, "items": [
                {"graph": "resources | where compliant == false", "waf": "security", "text": "First"},
                {"graph": "resources | where compliant == false", "waf": "cost", "text": "Shared"},
                {"graph": "resources | where compliant == true", "waf": "reliability", "text": "Second"}]}))
        checklist_folder = MagicMock()
        checklist_folder.exists.return_value = True
        checklist_folder.glob.return_value = [checklist_file]
        fake_path = MagicMock()
        fake_path.return_value.resolve.return_value.parent.parent.__truediv__.return_value = checklist_folder
        root = NS(name="root", display_name="Root", children=[
            NS(name="child", display_name="Child", type="managementGroups", children=[]),
            NS(name="sub0", display_name="First", type="subscriptions")])
        credential = NS(get_token=lambda *args, **kwargs: NS(token="fixture", expires_on=9999999999))
        with contextlib.ExitStack() as stack:
            stack.enter_context(patch("requests.sessions.Session.send",
                                     side_effect=AssertionError("Offline test attempted a network request")))
            stack.enter_context(patch.dict("os.environ", {"AZWORKSHOP_WORKERS": str(workers),
                                                        "AZWORKSHOP_SUBSCRIPTION_IDS": ""}))
            stack.enter_context(patch.object(collection, "_query_pages", side_effect=query))
            stack.enter_context(patch.object(collection.auth, "list_enabled_subscriptions", return_value=subscriptions))
            stack.enter_context(patch.object(httpretry.requests, "request", side_effect=request))
            stack.enter_context(patch.object(module, "make_output_path", return_value="fixture.xlsx"))
            stack.enter_context(patch.object(module, "save", side_effect=lambda wb, path: saved.append(workbook_snapshot(wb))))
            if hasattr(module, "datetime"):
                stack.enter_context(patch.object(module, "datetime", FrozenDateTime))
            if module is discovery:
                stack.enter_context(patch.object(discovery, "SecretClient", Vault))
                stack.enter_context(patch.object(discovery, "CertificateClient", Vault))
            if module is governance:
                stack.enter_context(patch("azure.mgmt.subscription.SubscriptionClient",
                                          return_value=NS(tenants=NS(list=lambda: iter([NS(tenant_id="tenant")])))))
                stack.enter_context(patch.object(governance, "ManagementGroupsMgmtClient",
                                                return_value=NS(management_groups=NS(get=lambda *a, **kw: root))))
            if module is metrics:
                Monitor.calls = []
                stack.enter_context(patch.object(metrics, "MonitorManagementClient", Monitor))
                stack.enter_context(patch.object(metrics, "get_app_service_plan_monthly_cost", return_value=(10, "USD")))
            if module is checklists:
                stack.enter_context(patch.object(checklists, "Path", fake_path))
            with contextlib.redirect_stdout(io.StringIO()):
                result = module.run(credential=credential, subscription_ids=["sub0", "sub1"])
        self.assertEqual(result, "fixture.xlsx")
        self.assertEqual(len(saved), 1)
        return saved[0], sorted(queries), sorted(requests, key=lambda r: (r[0], r[1])), list(Monitor.calls)

    def test_all_seven_collectors_have_identical_serial_parallel_outputs_and_coverage(self):
        for module in [discovery, advisor, finops, metrics, governance, security, checklists]:
            with self.subTest(collector=module.__name__):
                serial, queries1, requests1, metrics1 = self.execute(module, 1)
                parallel, queries4, requests4, metrics4 = self.execute(module, 4)
                self.assertEqual(parallel, serial)
                self.assertEqual(queries4, queries1)
                self.assertEqual(requests4, requests1)
                self.assertTrue(queries4)
                if module is metrics:
                    self.assertEqual(sorted(metrics4), sorted(metrics1))
                    self.assertEqual(len(metrics4), 15)
                    self.assertEqual(sum(name == "cpu_percent" for _, name in metrics4), 1)
                    self.assertEqual(dict(parallel)["DiagnosticsCoverage"][-1][5], "Error/NotSupported")
                if module is finops:
                    self.assertEqual(len(dict(parallel)["ActualCost"]), 5)
                    self.assertEqual(len(dict(parallel)["Budgets"]), 5)
                    self.assertEqual(len(dict(parallel)["ReservationDetails"]), 5)
                if module is checklists:
                    self.assertEqual(len(queries4), 1)  # Three checks, two unique queries, one batch.
                    self.assertEqual(len(dict(parallel)["Findings"]), 4)

    def test_defender_exact_page_limit_is_reported_as_partial(self):
        export = security.SecurityExport(NS(get_token=lambda *a: NS(token="fixture")), ["sub"], 30)
        response = NS(json=lambda: {"value": [{"id": "first"}, {"id": "second"}],
                                    "@odata.nextLink": "must-not-fetch"})
        with patch.object(security, "request_with_retry", return_value=response) as request, \
                contextlib.redirect_stdout(io.StringIO()):
            export.collect_defender_endpoint(2)
        self.assertEqual(request.call_count, 3)
        self.assertEqual([status["Status"] for status in export.source_status], ["Partial"] * 3)
        self.assertEqual([status["Records"] for status in export.source_status], [2] * 3)

    def test_security_failed_source_keeps_all_other_sources_and_error_text(self):
        export = security.SecurityExport(object(), ["sub"], 30)

        def query(_, __, text):
            if text == security.POSTURE_QUERIES["SecureScores"]:
                raise ValueError("fixture permission denied")
            return [{"id": "row"}]

        with patch.object(security, "run_query", side_effect=query), contextlib.redirect_stdout(io.StringIO()) as output:
            export.collect_posture()
        self.assertEqual(len(export.wb.worksheets), 7)
        self.assertIn("fixture permission denied", export.wb["SecureScores"]["A2"].value)
        self.assertEqual(export.source_status[0]["Status"], "Partial")
        self.assertEqual(export.source_status[0]["Records"], 6)
        self.assertIn("fixture permission denied", output.getvalue())

    def test_launcher_reuses_discovered_metadata_and_keeps_phase_output_context(self):
        subscription = NS(subscription_id="sub0", display_name="First")
        contexts = []

        def phase(**kwargs):
            import os
            contexts.append((os.environ["AZWORKSHOP_OUTPUT"], kwargs["credential"], kwargs["subscription_ids"]))
            self.assertEqual(collection.subscription_name_map(kwargs["credential"]), {"sub0": "First"})
            return "fixture.xlsx"

        with contextlib.ExitStack() as stack:
            stack.enter_context(patch("requests.sessions.Session.send",
                                     side_effect=AssertionError("Offline test attempted a network request")))
            stack.enter_context(patch.dict("os.environ", {}, clear=False))
            stack.enter_context(patch.object(sys, "argv", ["launch_workshop.py", "--output-dir",
                                                         "collection-fixture", "--subscription-ids", "sub0"]))
            stack.enter_context(patch.object(Path, "exists", return_value=False))
            stack.enter_context(patch.object(Path, "mkdir"))
            stack.enter_context(patch.object(launcher, "get_credential", return_value=object()))
            discover = stack.enter_context(patch.object(launcher, "list_enabled_subscriptions",
                                                       return_value=[subscription]))
            stack.enter_context(patch.object(collection.auth, "list_enabled_subscriptions",
                                             side_effect=AssertionError("Metadata was unnecessarily rediscovered")))
            stack.enter_context(patch.object(launcher, "_newest_xlsx", return_value=Path("fixture.xlsx")))
            stack.enter_context(patch.object(launcher, "_is_valid_xlsx", return_value=True))
            stack.enter_context(patch.object(launcher.subprocess, "run"))
            for module in [discovery, advisor, finops, metrics, governance, security, checklists]:
                stack.enter_context(patch.object(module, "run", side_effect=phase))
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(launcher.main(), 0)
        self.assertEqual(discover.call_count, 1)
        self.assertEqual(len(contexts), 7)
        self.assertEqual([Path(context[0]).name for context in contexts],
                         ["01_Discovery", "02_Advisor", "02_Advisor", "03_Metrics",
                          "04_Governance", "05_Security", "06_Checklists"])
        self.assertTrue(all(context[1] is contexts[0][1] for context in contexts))
        self.assertTrue(all(context[2] == ["sub0"] for context in contexts))


if __name__ == "__main__":
    unittest.main()
