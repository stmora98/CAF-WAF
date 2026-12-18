"""Offline concurrency, pagination and retry contracts (no Azure requests)."""
import contextlib
import io
from pathlib import Path
import sys
import threading
import time
import unittest
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "python"))
import bootstrap
with patch.object(bootstrap, "ensure_dependencies"):
    import collection_io as collection
    import phase6_checklists as checklists

from azure.core.exceptions import HttpResponseError


def http_error(status):
    error = HttpResponseError(message="fixture HTTP " + str(status))
    error.status_code = status
    return error


class Client:
    instances = []
    responses = []
    requests = []

    def __init__(self, credential):
        self.closed = False
        self.thread = threading.get_ident()
        self.instances.append(self)

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.close()

    def close(self):
        self.closed = True

    def resources(self, request):
        assert threading.get_ident() == self.thread
        self.requests.append(request)
        result = self.responses.pop(0)
        if isinstance(result, Exception):
            raise result
        return result


class CollectionContracts(unittest.TestCase):
    def setUp(self):
        Client.instances, Client.responses, Client.requests = [], [], []

    def test_shared_throttle_and_python_override(self):
        import os
        with patch.dict(os.environ, {}, clear=True):
            self.assertEqual(collection.worker_limit(), 4)
            os.environ["AZWORKSHOP_COLLECTION_THROTTLE"] = "7"
            self.assertEqual(collection.worker_limit(), 7)
            os.environ["AZWORKSHOP_WORKERS"] = "2"
            self.assertEqual(collection.worker_limit(), 2)
            os.environ["AZWORKSHOP_COLLECTION_THROTTLE"] = "invalid-but-overridden"
            self.assertEqual(collection.worker_limit(), 2)

    def test_throttle_values_outside_strict_bounds_fail_explicitly(self):
        import os
        for name in ("AZWORKSHOP_COLLECTION_THROTTLE", "AZWORKSHOP_WORKERS"):
            for value in ("", "invalid", "1.5", "0", "-1", "17", "99"):
                with self.subTest(name=name, value=value), patch.dict(os.environ, {name: value}, clear=True):
                    with self.assertRaisesRegex(ValueError, name + " must be an integer from 1 through 16"):
                        collection.worker_limit()
            for value in ("1", "16"):
                with self.subTest(name=name, value=value), patch.dict(os.environ, {name: value}, clear=True):
                    self.assertEqual(collection.worker_limit(), int(value))

    def test_full_arg_pages_and_same_retry_settings(self):
        Client.responses = [
            SimpleNamespace(data=[{"id": i} for i in range(1000)], skip_token="second"),
            http_error(429),
            SimpleNamespace(data=[{"id": i} for i in range(1000, 2000)], skip_token="third"),
            SimpleNamespace(data=[{"id": 2000}], skip_token=None),
        ]
        output = io.StringIO()
        with patch.object(collection, "ResourceGraphClient", Client), \
                patch.object(collection.time, "sleep") as sleep, \
                patch.object(collection.random, "uniform", return_value=0), contextlib.redirect_stdout(output):
            rows = collection.run_query(object(), ["sub-a", "sub-b"], "resources", max_attempts=6)
        self.assertEqual(rows, [{"id": i} for i in range(2001)])
        self.assertEqual([request.options.skip_token for request in Client.requests],
                         [None, "second", "second", "third"])
        self.assertTrue(all(request.subscriptions == ["sub-a", "sub-b"] for request in Client.requests))
        self.assertEqual(sleep.call_args.args, (2,))
        self.assertIn("HTTP 429", output.getvalue())
        self.assertTrue(Client.instances[0].closed)

    def test_permission_and_exhausted_retry_errors_are_not_hidden(self):
        for status, attempts in [(403, 1), (503, 3)]:
            Client.responses = [http_error(status) for _ in range(attempts)]
            with patch.object(collection, "ResourceGraphClient", Client), \
                    patch.object(collection.time, "sleep"), contextlib.redirect_stdout(io.StringIO()):
                with self.assertRaises(HttpResponseError):
                    collection.run_query(object(), ["sub"], "resources", max_attempts=3)
            self.assertFalse(Client.responses)

    def test_single_flight_copies_rows_and_failed_calls_can_retry(self):
        credential = collection.CollectionCredential(object())
        calls = []
        gate = threading.Event()

        def query(*args):
            calls.append(args)
            gate.wait(1)
            return [{"id": "one", "tags": {"original": True}}]

        with patch.object(collection, "_query_pages", side_effect=query):
            gate.set()
            results = list(collection.ordered_map(
                lambda _: collection.run_query(credential, ["sub"], "same"), range(12), workers=4))
            self.assertEqual(len(calls), 1)
            results[0][0]["tags"]["original"] = False
            self.assertTrue(results[1][0]["tags"]["original"])
            collection.run_query(credential, ["other-scope"], "same")
            self.assertEqual(len(calls), 2)

        with patch.object(collection, "_query_pages", side_effect=[http_error(403), [{"id": "retry"}]]) as query:
            with self.assertRaises(HttpResponseError):
                collection.run_query(credential, ["sub"], "failure")
            self.assertEqual(collection.run_query(credential, ["sub"], "failure"), [{"id": "retry"}])
            self.assertEqual(query.call_count, 2)

    def test_ordered_map_bounds_work_and_demonstrates_parallel_io(self):
        lock, gate = threading.Lock(), threading.Barrier(4)
        active = maximum = 0

        def parallel(value):
            nonlocal active, maximum
            with lock:
                active += 1
                maximum = max(maximum, active)
            gate.wait(timeout=3)
            with lock:
                active -= 1
            return value * value

        self.assertEqual(list(collection.ordered_map(parallel, range(12), workers=4)),
                         [i * i for i in range(12)])
        self.assertEqual(maximum, 4)
        with self.assertRaisesRegex(ValueError, "worker failure"):
            list(collection.ordered_map(lambda _: (_ for _ in ()).throw(ValueError("worker failure")),
                                        range(3), workers=2))

        def slow(value):
            time.sleep(0.02)
            return value

        start = time.perf_counter()
        serial = list(collection.ordered_map(slow, range(12), workers=1))
        serial_seconds = time.perf_counter() - start
        start = time.perf_counter()
        parallel_result = list(collection.ordered_map(slow, range(12), workers=4))
        parallel_seconds = time.perf_counter() - start
        self.assertEqual(serial, parallel_result)
        # Concurrency is proven by the barrier, not a flaky wall-clock threshold.
        print("Offline I/O benchmark: serial={:.3f}s parallel={:.3f}s speedup={:.2f}x".format(
            serial_seconds, parallel_seconds, serial_seconds / parallel_seconds))

    def test_arm_and_cost_pagination_preserve_request_and_all_rows(self):
        pages = [
            {"value": [{"id": 1}], "nextLink": "arm-next"},
            {"value": [{"id": 2}], "@odata.nextLink": "odata-next"},
            {"value": [{"id": 3}]},
            {"properties": {"columns": [{"name": "Cost"}], "rows": [[1]], "nextLink": "cost-next"}},
            {"properties": {"columns": [{"name": "Cost"}], "rows": [[2]]}},
        ]
        with patch.object(collection, "request_with_retry",
                          side_effect=[SimpleNamespace(json=lambda page=page: page) for page in pages]) as request:
            arm = list(collection.rest_pages("GET", "arm", {"Auth": "fixture"}))
            body = {"type": "ActualCost"}
            cost = list(collection.rest_pages("POST", "cost", {"Auth": "fixture"}, json_body=body))
        self.assertEqual([r["id"] for page in arm for r in page["value"]], [1, 2, 3])
        self.assertEqual([row for page in cost for row in page["properties"]["rows"]], [[1], [2]])
        self.assertEqual([call.args[1] for call in request.call_args_list],
                         ["arm", "arm-next", "odata-next", "cost", "cost-next"])
        self.assertEqual(request.call_args.kwargs["json_body"], body)

    def test_metadata_once_and_credential_access_serialized(self):
        lock = threading.Lock()
        active = maximum = 0

        class Credential:
            def get_token(self, *args, **kwargs):
                nonlocal active, maximum
                with lock:
                    active += 1
                    maximum = max(maximum, active)
                time.sleep(0.002)
                with lock:
                    active -= 1
                return "token"

        credential = collection.CollectionCredential(Credential())
        subscription = SimpleNamespace(subscription_id="sub", display_name="Subscription")
        with patch.object(collection.auth, "list_enabled_subscriptions", return_value=[subscription]) as discover:
            self.assertEqual(collection.resolve_subscription_ids(credential), ["sub"])
            self.assertEqual(collection.subscription_name_map(credential), {"sub": "Subscription"})
            self.assertEqual(collection.list_enabled_subscriptions(credential), [subscription])
            self.assertEqual(discover.call_count, 1)
        self.assertEqual(list(collection.ordered_map(lambda _: credential.get_token("scope"), range(8))), ["token"] * 8)
        self.assertEqual(maximum, 1)

    def test_checklist_batch_failure_bisects_without_losing_good_queries(self):
        def query(credential, subscriptions, text):
            if "bad" in text:
                raise ValueError("unsupported fixture query")
            if text.startswith("union"):
                return [{"id": "good-a", "compliant": False, "__batchIdx": 0},
                        {"id": "good-b", "compliant": True, "__batchIdx": 1}]
            return [{"id": text, "compliant": False}]

        with patch.object(checklists, "run_query", side_effect=query) as execute, \
                contextlib.redirect_stdout(io.StringIO()) as output:
            rows, failed = checklists._execute_batch(object(), ["sub"], ["a", "b", "bad"])
        self.assertEqual(rows, [[{"id": "a", "compliant": False}],
                                [{"id": "b", "compliant": False}], []])
        self.assertEqual(failed, 1)
        self.assertEqual(execute.call_count, 5)
        self.assertIn("unsupported fixture query", output.getvalue())
        self.assertIn("bad", output.getvalue())
        self.assertTrue(execute.call_args_list[0].args[2].startswith("union isfuzzy=false"))

    def test_checklist_invalid_batch_marker_replays_all_queries(self):
        with patch.object(checklists, "run_query", side_effect=[
                [{"id": "unmarked"}], [{"id": "a"}], [{"id": "b"}]]), \
                contextlib.redirect_stdout(io.StringIO()):
            rows, failed = checklists._execute_batch(object(), ["sub"], ["a", "b"])
        self.assertEqual(rows, [[{"id": "a"}], [{"id": "b"}]])
        self.assertEqual(failed, 0)

    def test_query_sheets_are_ordered_and_only_owner_writes_workbook(self):
        owner = threading.get_ident()
        from common.excelio import new_workbook
        workbook = new_workbook()
        writes = []

        def write(*args, **kwargs):
            writes.append((threading.get_ident(), args[1], args[2]))
            return len(args[2])

        with patch.object(collection, "run_query", side_effect=lambda _, __, text: [{"id": text}]), \
                patch.object(collection, "add_sheet", side_effect=write), \
                contextlib.redirect_stdout(io.StringIO()):
            sheets = collection.QuerySheets(object(), ["sub"], workbook, "empty")
            first = sheets("First", "query-a")
            sheets("Second", "query-b")
            self.assertEqual(list(first), [{"id": "query-a"}])
            sheets.close()
        self.assertEqual(writes, [(owner, "First", [{"id": "query-a"}]),
                                  (owner, "Second", [{"id": "query-b"}])])

    def test_phase_cleanup_reuses_worker_client_and_does_not_replay_retry_cache(self):
        credential = collection.CollectionCredential(object())
        Client.responses = [
            SimpleNamespace(data=[{"id": "first"}], skip_token=None),
            SimpleNamespace(data=[{"id": "other"}], skip_token=None),
            SimpleNamespace(data=[{"id": "retried"}], skip_token=None),
        ]

        @collection.collection_phase
        def phase(credential=None, subscription_ids=None):
            first = collection.run_query(credential, subscription_ids, "first")
            collection.run_query(credential, subscription_ids, "first")
            collection.run_query(credential, subscription_ids, "other")
            raise ValueError(first[0]["id"])

        with patch.object(collection, "ResourceGraphClient", Client):
            with self.assertRaisesRegex(ValueError, "first"):
                phase(credential, ["sub"])
            self.assertEqual(len(Client.instances), 1)
            self.assertTrue(Client.instances[0].closed)
            self.assertFalse(credential._queries)
            self.assertEqual(collection.run_query(credential, ["sub"], "first"), [{"id": "retried"}])
            self.assertEqual(len(Client.instances), 2)
        for close in credential._closers:
            close()

    def test_rest_retry_after_errors_and_page_errors_remain_visible(self):
        from common import httpretry
        responses = [
            SimpleNamespace(status_code=429, headers={"Retry-After": "7"}, raise_for_status=lambda: None),
            SimpleNamespace(status_code=200, headers={}, raise_for_status=lambda: None,
                            json=lambda: {"value": [{"id": 1}], "nextLink": "second"}),
        ]
        with patch.object(httpretry.requests, "request", side_effect=responses + [http_error(403)]), \
                patch.object(httpretry.time, "sleep") as sleep, contextlib.redirect_stdout(io.StringIO()) as output:
            pages = collection.rest_pages("GET", "first", {})
            self.assertEqual(next(pages)["value"], [{"id": 1}])
            with self.assertRaises(HttpResponseError):
                next(pages)
        self.assertEqual(sleep.call_args.args, (7,))
        self.assertIn("HTTP 429", output.getvalue())

    def test_dependency_probes_only_once_per_process(self):
        with patch.object(bootstrap, "_dependencies_checked", False), \
                patch.object(bootstrap.importlib, "import_module") as probe:
            bootstrap.ensure_dependencies()
            bootstrap.ensure_dependencies()
        self.assertEqual(probe.call_count, len(bootstrap._PROBE_MODULES))


if __name__ == "__main__":
    unittest.main()
