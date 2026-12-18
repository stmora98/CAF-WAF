"""Run-scoped, bounded I/O scheduling; workbook writes stay on the caller thread."""
from __future__ import annotations

from collections import deque
from concurrent.futures import Future, ThreadPoolExecutor
from contextlib import contextmanager
from copy import deepcopy
from functools import wraps
import inspect
import os
import random
import threading
import time

from azure.core.exceptions import HttpResponseError
from azure.mgmt.resourcegraph import ResourceGraphClient
from azure.mgmt.resourcegraph.models import QueryRequest, QueryRequestOptions

from common import auth
from common.excelio import add_sheet
from common.httpretry import request_with_retry


def worker_limit():
    """One knob for offline comparison or throttled tenants; never unbounded."""
    name = ("AZWORKSHOP_WORKERS" if "AZWORKSHOP_WORKERS" in os.environ
            else "AZWORKSHOP_COLLECTION_THROTTLE")
    value = os.environ.get(name, "4")
    try:
        limit = int(value)
    except ValueError:
        raise ValueError(f"{name} must be an integer from 1 through 16; got {value!r}.") from None
    if not 1 <= limit <= 16:
        raise ValueError(f"{name} must be an integer from 1 through 16; got {value!r}.")
    return limit


def ordered_map(function, items, workers=None):
    """Keep at most twice the worker count in flight and yield in input order."""
    limit = workers or worker_limit()
    iterator = iter(items)
    with ThreadPoolExecutor(max_workers=limit) as executor:
        pending = deque()
        for _ in range(limit * 2):
            try:
                pending.append(executor.submit(function, next(iterator)))
            except StopIteration:
                break
        while pending:
            yield pending.popleft().result()
            try:
                pending.append(executor.submit(function, next(iterator)))
            except StopIteration:
                pass


class CollectionCredential:
    """Serialize interactive credential access, not network collection.

    Metadata is scoped to this assessment, never a process-global tenant cache.
    Tokens themselves remain under azure-identity's expiry/refresh policy.
    """
    def __init__(self, credential, subscriptions=None):
        self.credential = credential
        self._lock = threading.RLock()
        self._subscriptions = subscriptions
        self._queries = {}
        self._pools = []
        self._closers = []
        self._local = threading.local()

    def get_token(self, *scopes, **kwargs):
        with self._lock:
            return self.credential.get_token(*scopes, **kwargs)

    def subscriptions(self):
        with self._lock:
            if self._subscriptions is None:
                self._subscriptions = auth.list_enabled_subscriptions(self)
            return list(self._subscriptions)


def collection_phase(function):
    """Preserve the legacy signature and share only assessment-scoped state."""
    signature = inspect.signature(function)

    @wraps(function)
    def wrapped(*args, **kwargs):
        bound = signature.bind_partial(*args, **kwargs)
        credential = bound.arguments.get("credential") or function.__globals__.get("get_credential", auth.get_credential)()
        if not isinstance(credential, CollectionCredential):
            credential = CollectionCredential(credential)
        bound.arguments["credential"] = credential
        try:
            return function(*bound.args, **bound.kwargs)
        finally:
            for pool in credential._pools:
                pool.shutdown(wait=True)
            credential._pools.clear()
            for close in credential._closers:
                close()
            credential._closers.clear()
            credential._local = threading.local()
            # A retry must query again rather than replaying a failed/stale snapshot.
            with credential._lock:
                credential._queries.clear()
    return wrapped


def list_enabled_subscriptions(credential):
    if isinstance(credential, CollectionCredential):
        return credential.subscriptions()
    return auth.list_enabled_subscriptions(credential)


def resolve_subscription_ids(credential):
    ids = [value for value in os.environ.get("AZWORKSHOP_SUBSCRIPTION_IDS", "").split(",") if value]
    if ids:
        return ids
    subscriptions = list_enabled_subscriptions(credential)
    if not subscriptions:
        raise RuntimeError("No enabled subscriptions are accessible in the current tenant.")
    return [sub.subscription_id for sub in subscriptions]


def subscription_name_map(credential):
    return {sub.subscription_id: sub.display_name for sub in list_enabled_subscriptions(credential)}


@contextmanager
def _resource_graph_client(credential):
    if not isinstance(credential, CollectionCredential):
        with ResourceGraphClient(credential) as client:
            yield client
        return
    if not hasattr(credential._local, "graph"):
        credential._local.graph = ResourceGraphClient(credential)
        with credential._lock:
            credential._closers.append(credential._local.graph.close)
    yield credential._local.graph


def _query_pages(credential, subscription_ids, query, page_size, max_attempts):
    # A transport belongs to one worker. Page traversal and SDK retries remain
    # sequential within that task; no shared requests.Session across threads.
    with _resource_graph_client(credential) as client:
        rows, skip_token = [], None
        while True:
            options = QueryRequestOptions(top=page_size, skip_token=skip_token, result_format="objectArray")
            request = QueryRequest(query=query, subscriptions=list(subscription_ids), options=options)
            for attempt in range(1, max(1, max_attempts) + 1):
                try:
                    response = client.resources(request)
                    break
                except HttpResponseError as exc:
                    status = exc.status_code or 0
                    if attempt >= max_attempts or status not in {408, 429, 500, 502, 503, 504}:
                        raise
                    delay = min(60, 2 ** attempt) + random.uniform(0, 1)
                    print(f"  Resource Graph throttled or unavailable (HTTP {status}). "
                          f"Retrying in {delay:.1f}s (attempt {attempt}/{max_attempts})...")
                    time.sleep(delay)
            rows.extend(response.data or [])
            skip_token = response.skip_token
            if not skip_token:
                return rows


def run_query(credential, subscription_ids, query, page_size=1000, max_attempts=6):
    """Single-flight identical queries, with independent copies for mutable callers."""
    if not isinstance(credential, CollectionCredential):
        return _query_pages(credential, subscription_ids, query, page_size, max_attempts)
    key = (tuple(subscription_ids), query, page_size, max_attempts)
    with credential._lock:
        future = credential._queries.get(key)
        owner = future is None
        if owner:
            future = credential._queries[key] = Future()
    if owner:
        try:
            future.set_result(_query_pages(credential, subscription_ids, query, page_size, max_attempts))
        except BaseException as exc:
            future.set_exception(exc)
            with credential._lock:
                credential._queries.pop(key, None)
            raise
    return deepcopy(future.result())


class DeferredRows:
    def __init__(self, future):
        self.future = future

    def __iter__(self):
        return iter(self.future.result())

    def __len__(self):
        return len(self.future.result())

    def __getitem__(self, index):
        return self.future.result()[index]


class QuerySheets:
    """Submit independent KQL calls now, export later in original sheet order."""
    def __init__(self, credential, subscription_ids, workbook, empty_message, transform=None):
        self.credential = credential
        self.subscription_ids = subscription_ids
        self.workbook = workbook
        self.empty_message = empty_message
        self.transform = transform
        self.pending = []
        self.executor = ThreadPoolExecutor(max_workers=worker_limit())
        if isinstance(credential, CollectionCredential):
            credential._pools.append(self.executor)

    def query(self, query):
        return DeferredRows(self.executor.submit(run_query, self.credential, self.subscription_ids, query))

    def add(self, sheet, rows):
        self.pending.append((sheet, rows))

    def __call__(self, sheet, query):
        rows = self.query(query)
        self.add(sheet, rows)
        return rows

    def flush(self):
        pending, self.pending = self.pending, []
        try:
            for sheet, deferred in pending:
                rows = list(deferred)
                if self.transform:
                    self.transform(rows)
                count = add_sheet(self.workbook, sheet, rows, empty_message=self.empty_message)
                print(f"  [{sheet}] {count} rows")
        except BaseException:
            self.executor.shutdown(wait=True)
            raise

    def close(self):
        try:
            self.flush()
        finally:
            self.executor.shutdown(wait=True)


def rest_pages(method, url, headers, json_body=None, timeout=60):
    """ARM value and Cost Management properties pages, using existing retries."""
    while url:
        payload = request_with_retry(method, url, headers=headers, json_body=json_body, timeout=timeout).json()
        yield payload
        url = payload.get("nextLink") or payload.get("@odata.nextLink") or payload.get("properties", {}).get("nextLink")


def subscription_rows(subscriptions, collect):
    """Each worker owns its rows; a partial page followed by an error keeps its rows."""
    for rows in ordered_map(collect, subscriptions):
        yield from rows


def prefetch(credential, function, items):
    executor = ThreadPoolExecutor(max_workers=worker_limit())
    if isinstance(credential, CollectionCredential):
        credential._pools.append(executor)
    futures = {item: executor.submit(function, item) for item in items}
    executor.shutdown(wait=False)
    return futures
