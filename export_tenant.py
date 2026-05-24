#!/usr/bin/env python3
"""Export Power BI / Fabric tenant metadata to a snapshot JSON file."""

from __future__ import annotations

import argparse
import json
import os
import statistics
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import msal
import requests
from dotenv import load_dotenv
from tqdm import tqdm

POWERBI_BASE = "https://api.powerbi.com/v1.0/myorg"
FABRIC_BASE = "https://api.fabric.microsoft.com/v1"
PBI_SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]
SCHEMA_VERSION = "1.0"
DEFAULT_TIMEOUT_SECONDS = 30

ALLOWED_FABRIC_ITEM_TYPES = {
    "Lakehouse",
    "Warehouse",
    "Notebook",
    "DataPipeline",
    "Eventhouse",
    "KQLDatabase",
    "MirroredDatabase",
}


@dataclass
class ExportContext:
    verbose: bool
    output_dir: Path
    errors_log_path: Path
    error_count: int = 0
    scanner_warning: Optional[str] = None

    def log(self, message: str) -> None:
        if self.verbose:
            print(message)

    def write_error(
        self,
        workspace_id: Optional[str],
        workspace_name: Optional[str],
        step: str,
        http_status: Optional[int],
        error_message: str,
    ) -> None:
        timestamp = datetime.now(timezone.utc).isoformat()
        ws_id = workspace_id or "-"
        ws_name = workspace_name or "-"
        status = str(http_status) if http_status is not None else "-"
        row = f"{timestamp} | {ws_id} | {ws_name} | {step} | {status} | {error_message}\n"
        self.errors_log_path.parent.mkdir(parents=True, exist_ok=True)
        with self.errors_log_path.open("a", encoding="utf-8") as handle:
            handle.write(row)
        self.error_count += 1


class ApiError(RuntimeError):
    def __init__(self, message: str, status_code: Optional[int] = None) -> None:
        super().__init__(message)
        self.status_code = status_code


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def parse_iso8601(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    text = value.strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    try:
        return datetime.fromisoformat(text)
    except ValueError:
        return None


def duration_seconds(start: Optional[str], end: Optional[str]) -> Optional[float]:
    s = parse_iso8601(start)
    e = parse_iso8601(end)
    if s and e:
        return max((e - s).total_seconds(), 0.0)
    return None


def response_json_or_empty(resp: requests.Response) -> Dict[str, Any]:
    if not resp.text.strip():
        return {}
    try:
        return resp.json()
    except ValueError:
        return {}


def api_call_with_retry(
    url: str,
    headers: Dict[str, str],
    context: ExportContext,
    *,
    params: Optional[Dict[str, Any]] = None,
    method: str = "GET",
    json_body: Optional[Dict[str, Any]] = None,
    timeout_seconds: int = DEFAULT_TIMEOUT_SECONDS,
    max_retries: int = 3,
) -> Optional[Dict[str, Any]]:
    method = method.upper()
    attempt = 0
    rate_waits = 0
    while attempt < max_retries:
        if context.verbose:
            params_str = f" params={params}" if params else ""
            context.log(f"[api] {method} {url}{params_str}")
        try:
            resp = requests.request(
                method=method,
                url=url,
                headers=headers,
                params=params,
                json=json_body,
                timeout=timeout_seconds,
            )
        except requests.RequestException as exc:
            attempt += 1
            if attempt >= max_retries:
                raise ApiError(f"Network error for {method} {url}: {exc}") from exc
            time.sleep(2 ** (attempt - 1))
            continue

        if resp.status_code == 429:
            # 429 does not consume a retry attempt; capped separately to avoid infinite loops.
            rate_waits += 1
            if rate_waits > 8:
                raise ApiError(
                    f"Rate limit persists after {rate_waits} waits: {method} {url}",
                    status_code=429,
                )
            time.sleep(int(resp.headers.get("Retry-After", "60")))
            continue

        if resp.status_code in (500, 502, 503):
            attempt += 1
            if attempt >= max_retries:
                raise ApiError(
                    f"{method} {url} failed with status {resp.status_code} after retries",
                    status_code=resp.status_code,
                )
            time.sleep(2 ** (attempt - 1))
            continue

        if resp.status_code in (403, 404):
            return None

        if resp.status_code >= 400:
            text = resp.text[:500].replace("\n", " ").strip()
            raise ApiError(
                f"{method} {url} failed with status {resp.status_code}: {text}",
                status_code=resp.status_code,
            )

        return response_json_or_empty(resp)

    raise ApiError(f"Failed after {max_retries} retries: {method} {url}")


def pbi_get_paged(
    url: str,
    headers: Dict[str, str],
    context: ExportContext,
    *,
    params: Optional[Dict[str, Any]] = None,
    timeout_seconds: int = DEFAULT_TIMEOUT_SECONDS,
) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    next_url: Optional[str] = url
    next_params = dict(params or {})
    while next_url:
        resp = api_call_with_retry(
            next_url,
            headers,
            context,
            params=next_params or None,
            timeout_seconds=timeout_seconds,
        )
        if resp is None:
            break
        results.extend(resp.get("value", []) or [])
        next_url = resp.get("@odata.nextLink")
        next_params = {}
    return results


def fabric_get_paged(
    url: str,
    headers: Dict[str, str],
    context: ExportContext,
    *,
    params: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    next_url: Optional[str] = url
    next_params = dict(params or {})
    while next_url:
        resp = api_call_with_retry(next_url, headers, context, params=next_params or None)
        if resp is None:
            break
        results.extend(resp.get("value", []) or [])
        token = resp.get("continuationToken")
        next_url = resp.get("continuationUri") if token else None
        next_params = {}
    return results


def guess_exported_by(token_result: Dict[str, Any], client_id: str, is_sp: bool) -> str:
    if is_sp:
        return f"ServicePrincipal:{client_id}"
    claims = token_result.get("id_token_claims") or {}
    if isinstance(claims, dict):
        return (
            claims.get("preferred_username")
            or claims.get("upn")
            or claims.get("email")
            or f"User:{client_id}"
        )
    return f"User:{client_id}"


def authenticate(
    tenant_id: str,
    client_id: str,
    client_secret: Optional[str],
) -> Tuple[str, str]:
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    if client_secret:
        app = msal.ConfidentialClientApplication(
            client_id=client_id,
            authority=authority,
            client_credential=client_secret,
        )
        result = app.acquire_token_for_client(scopes=PBI_SCOPE)
        if "access_token" not in result:
            raise RuntimeError(f"Service principal auth failed: {result}")
        return result["access_token"], guess_exported_by(result, client_id, True)

    app = msal.PublicClientApplication(client_id=client_id, authority=authority)
    flow = app.initiate_device_flow(scopes=PBI_SCOPE)
    if "user_code" not in flow:
        raise RuntimeError(f"Device flow init failed: {flow}")
    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise RuntimeError(f"Device flow auth failed: {result}")
    return result["access_token"], guess_exported_by(result, client_id, False)


def normalize_sensitivity_label(raw: Any) -> Optional[str]:
    if raw is None:
        return None
    if isinstance(raw, str):
        return raw or None
    if isinstance(raw, dict):
        for key in ("labelName", "displayName", "name", "id"):
            value = raw.get(key)
            if value:
                return str(value)
    return str(raw)


def default_schedule() -> Dict[str, Any]:
    return {
        "enabled": False,
        "days": [],
        "times": [],
        "localTimeZoneId": "UTC",
        "notifyOption": "NoNotification",
    }


def default_refresh_health(source: str = "unavailable") -> Dict[str, Any]:
    return {
        "source": source,
        "lastRefreshStatus": None,
        "lastRefreshStart": None,
        "lastRefreshEnd": None,
        "lastRefreshType": None,
        "refreshCount": 0,
        "refreshFailures": 0,
        "averageDurationSeconds": 0.0,
        "medianDurationSeconds": 0.0,
        "refreshesPerDay": 0.0,
        "schedule": default_schedule(),
        "refreshHistory": [],
    }


def map_members(raw_members: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    members: List[Dict[str, Any]] = []
    for entry in raw_members or []:
        role = (
            entry.get("groupUserAccessRight")
            or entry.get("workspaceAccessRight")
            or entry.get("role")
            or "Viewer"
        )
        identifier = (
            entry.get("identifier")
            or entry.get("graphId")
            or entry.get("emailAddress")
            or entry.get("id")
            or "-"
        )
        members.append(
            {
                "identifier": identifier,
                "displayName": entry.get("displayName") or entry.get("name") or identifier,
                "emailAddress": entry.get("emailAddress") or "",
                "principalType": entry.get("principalType") or "User",
                "role": role,
            }
        )
    return members


def map_reports(raw_reports: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    reports: List[Dict[str, Any]] = []
    for report in raw_reports or []:
        reports.append(
            {
                "id": report.get("id"),
                "name": report.get("name"),
                "reportType": report.get("reportType") or "PowerBIReport",
                "datasetId": report.get("datasetId"),
                "sensitivityLabel": normalize_sensitivity_label(
                    report.get("sensitivityLabel")
                    or report.get("sensitivityLabelId")
                    or report.get("sensitivity")
                ),
            }
        )
    return reports


def map_datasets(raw_datasets: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    models: List[Dict[str, Any]] = []
    for ds in raw_datasets or []:
        endorsement = ds.get("endorsement")
        if not endorsement and isinstance(ds.get("endorsementDetails"), dict):
            endorsement = ds["endorsementDetails"].get("endorsement")
        models.append(
            {
                "id": ds.get("id"),
                "name": ds.get("name"),
                "configuredBy": ds.get("configuredBy") or ds.get("owner") or "",
                "isRefreshable": bool(ds.get("isRefreshable", False)),
                "isOnPremGatewayRequired": bool(ds.get("isOnPremGatewayRequired", False)),
                "targetStorageMode": ds.get("targetStorageMode") or ds.get("storageMode") or "Abf",
                "endorsement": endorsement or "None",
                "sensitivityLabel": normalize_sensitivity_label(
                    ds.get("sensitivityLabel") or ds.get("sensitivityLabelId")
                ),
                "upstreamDataflows": [],
                "datasources": [],
                "refreshHealth": default_refresh_health(),
            }
        )
    return models


def map_dataflows(raw_dataflows: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    dataflows: List[Dict[str, Any]] = []
    for flow in raw_dataflows or []:
        dataflows.append(
            {
                "objectId": flow.get("objectId") or flow.get("id"),
                "name": flow.get("name"),
                "description": flow.get("description") or "",
                "modifiedDateTime": flow.get("modifiedDateTime") or flow.get("configuredByTime"),
                "sensitivityLabel": normalize_sensitivity_label(
                    flow.get("sensitivityLabel") or flow.get("sensitivityLabelId")
                ),
            }
        )
    return dataflows


def get_workspace_tier(workspace: Dict[str, Any], capacity_index: Dict[str, Dict[str, Any]]) -> str:
    if not workspace.get("isOnDedicatedCapacity"):
        return "shared"
    cap_id = workspace.get("capacityId")
    if not cap_id:
        return "shared"
    sku = str(capacity_index.get(cap_id, {}).get("sku", "")).upper()
    if sku.startswith("F"):
        return "fabric"
    if sku.startswith("P"):
        return "premium"
    if sku.startswith("A"):
        return "embedded"
    return "shared"


def load_capacities(headers: Dict[str, str], context: ExportContext) -> List[Dict[str, Any]]:
    url = f"{POWERBI_BASE}/admin/capacities"
    raw_caps = pbi_get_paged(url, headers, context)
    capacities: List[Dict[str, Any]] = []
    for cap in raw_caps:
        admins = cap.get("admins") or []
        capacities.append(
            {
                "id": cap.get("id"),
                "displayName": cap.get("displayName"),
                "sku": cap.get("sku"),
                "region": cap.get("region"),
                "state": cap.get("state"),
                "admins": admins if isinstance(admins, list) else [],
            }
        )
    return capacities


def load_workspaces(
    headers: Dict[str, str],
    context: ExportContext,
    *,
    include_personal: bool,
    include_deleted: bool,
    workspace_id: Optional[str],
) -> List[Dict[str, Any]]:
    workspaces_raw: List[Dict[str, Any]] = []
    base_url = f"{POWERBI_BASE}/admin/groups"
    expand_safe = "users,reports,datasets"

    if workspace_id:
        url = f"{base_url}/{workspace_id}"
        resp = api_call_with_retry(
            url,
            headers,
            context,
            params={"$expand": "users,reports,datasets,dataflows"},
            timeout_seconds=DEFAULT_TIMEOUT_SECONDS,
        )
        if resp:
            workspaces_raw = [resp]
        else:
            raise RuntimeError(f"Workspace {workspace_id} not found or inaccessible.")
    else:
        skip = 0
        page_size = 5000
        while True:
            params = {"$top": page_size, "$skip": skip, "$expand": expand_safe}
            resp = api_call_with_retry(
                base_url,
                headers,
                context,
                params=params,
                timeout_seconds=DEFAULT_TIMEOUT_SECONDS,
            )
            page = (resp or {}).get("value", [])
            if not page:
                break
            workspaces_raw.extend(page)
            if len(page) < page_size:
                break
            skip += page_size

    id_to_dataflows: Dict[str, List[Dict[str, Any]]] = {}
    if workspaces_raw:
        try:
            if workspace_id:
                ws = workspaces_raw[0]
                id_to_dataflows[ws.get("id")] = ws.get("dataflows") or []
            else:
                skip = 0
                page_size = 5000
                while True:
                    params = {"$top": page_size, "$skip": skip, "$expand": "dataflows"}
                    resp = api_call_with_retry(
                        base_url,
                        headers,
                        context,
                        params=params,
                        timeout_seconds=DEFAULT_TIMEOUT_SECONDS,
                    )
                    page = (resp or {}).get("value", [])
                    if not page:
                        break
                    for ws in page:
                        id_to_dataflows[ws.get("id")] = ws.get("dataflows") or []
                    if len(page) < page_size:
                        break
                    skip += page_size
        except ApiError as exc:
            context.log(f"[warn] separate dataflows expand failed: {exc}")

    mapped: List[Dict[str, Any]] = []
    apply_default_filters = workspace_id is None
    for ws in workspaces_raw:
        ws_type = ws.get("type") or "Workspace"
        ws_state = ws.get("state") or "Active"
        if apply_default_filters and not include_personal and ws_type == "PersonalGroup":
            continue
        if apply_default_filters and not include_deleted and ws_state == "Deleted":
            continue
        mapped.append(
            {
                "id": ws.get("id"),
                "name": ws.get("name"),
                "type": ws_type,
                "state": ws_state,
                "capacityId": ws.get("capacityId"),
                "capacityTier": "shared",
                "fabricEnabled": False,
                "isOnDedicatedCapacity": bool(ws.get("isOnDedicatedCapacity", False)),
                "description": ws.get("description") or "",
                "members": map_members(ws.get("users") or []),
                "reports": map_reports(ws.get("reports") or []),
                "semanticModels": map_datasets(ws.get("datasets") or []),
                "dataflows": map_dataflows(
                    id_to_dataflows.get(ws.get("id"), ws.get("dataflows") or [])
                ),
                "fabricItems": [],
                "apps": [],
            }
        )
    return mapped


def load_datasources_for_models(
    headers: Dict[str, str],
    context: ExportContext,
    workspaces: List[Dict[str, Any]],
) -> None:
    jobs: List[Tuple[Dict[str, Any], Dict[str, Any]]] = []
    for ws in workspaces:
        for model in ws["semanticModels"]:
            if model.get("isRefreshable") or model.get("isOnPremGatewayRequired"):
                jobs.append((ws, model))

    def fetch_for_model(workspace: Dict[str, Any], model: Dict[str, Any]) -> List[Dict[str, Any]]:
        dataset_id = model.get("id")
        if not dataset_id:
            return []
        url = f"{POWERBI_BASE}/admin/datasets/{dataset_id}/datasources"
        resp = api_call_with_retry(url, headers, context)
        if resp is None:
            return []
        rows = resp.get("value", []) or []
        out: List[Dict[str, Any]] = []
        for row in rows:
            gateway_id = row.get("gatewayId")
            gateway_type = row.get("gatewayType")
            if not gateway_type and gateway_id:
                gateway_type = "Enterprise"
            elif not gateway_type:
                gateway_type = "Cloud"
            out.append(
                {
                    "datasourceType": row.get("datasourceType"),
                    "datasourceId": row.get("datasourceId"),
                    "gatewayId": gateway_id,
                    "gatewayType": gateway_type,
                    "connectionDetails": row.get("connectionDetails") or {},
                    "connectionString": row.get("connectionString"),
                }
            )
        return out

    if not jobs:
        return

    with ThreadPoolExecutor(max_workers=3) as pool:
        future_map = {
            pool.submit(fetch_for_model, ws, model): (ws, model)
            for ws, model in jobs
        }
        for future in tqdm(as_completed(future_map), total=len(future_map), desc="Datasources"):
            ws, model = future_map[future]
            try:
                model["datasources"] = future.result()
            except ApiError as exc:
                context.write_error(
                    ws.get("id"),
                    ws.get("name"),
                    "datasources",
                    exc.status_code,
                    str(exc),
                )
                model["datasources"] = []
            except Exception as exc:  # noqa: BLE001
                context.write_error(
                    ws.get("id"),
                    ws.get("name"),
                    "datasources",
                    None,
                    str(exc),
                )
                model["datasources"] = []


def schedule_from_refreshable(refresh_schedule: Any) -> Dict[str, Any]:
    if not isinstance(refresh_schedule, dict):
        return default_schedule()
    return {
        "enabled": bool(refresh_schedule.get("enabled", False)),
        "days": refresh_schedule.get("days") or [],
        "times": refresh_schedule.get("times") or [],
        "localTimeZoneId": refresh_schedule.get("localTimeZoneId") or "UTC",
        "notifyOption": refresh_schedule.get("notifyOption") or "NoNotification",
    }


def refresh_health_from_refreshable(refreshable: Dict[str, Any]) -> Dict[str, Any]:
    health = default_refresh_health(source="refreshables_api")
    last = refreshable.get("lastRefresh") or {}
    health.update(
        {
            "lastRefreshStatus": last.get("status"),
            "lastRefreshStart": last.get("startTime"),
            "lastRefreshEnd": last.get("endTime"),
            "lastRefreshType": last.get("refreshType"),
            "refreshCount": int(refreshable.get("refreshCount") or 0),
            "refreshFailures": int(refreshable.get("refreshFailures") or 0),
            "averageDurationSeconds": float(refreshable.get("averageDuration") or 0.0),
            "medianDurationSeconds": float(refreshable.get("medianDuration") or 0.0),
            "refreshesPerDay": float(refreshable.get("refreshesPerDay") or 0.0),
            "schedule": schedule_from_refreshable(refreshable.get("refreshSchedule")),
        }
    )
    return health


def history_row_from_group_refresh(entry: Dict[str, Any]) -> Dict[str, Any]:
    started = entry.get("startTime")
    ended = entry.get("endTime")
    return {
        "started": started,
        "ended": ended,
        "durationSeconds": duration_seconds(started, ended),
        "type": entry.get("refreshType"),
        "status": entry.get("status"),
        "serviceExceptionJson": entry.get("serviceExceptionJson"),
    }


def refresh_health_from_group_history(history_rows: List[Dict[str, Any]]) -> Dict[str, Any]:
    health = default_refresh_health(source="group_endpoint")
    if not history_rows:
        return health
    latest = history_rows[0]
    durations = [
        row["durationSeconds"]
        for row in history_rows
        if isinstance(row.get("durationSeconds"), (int, float))
    ]
    failures = [row for row in history_rows if str(row.get("status")) == "Failed"]
    avg = float(sum(durations) / len(durations)) if durations else 0.0
    med = float(statistics.median(durations)) if durations else 0.0
    health.update(
        {
            "lastRefreshStatus": latest.get("status"),
            "lastRefreshStart": latest.get("started"),
            "lastRefreshEnd": latest.get("ended"),
            "lastRefreshType": latest.get("type"),
            "refreshCount": len(history_rows),
            "refreshFailures": len(failures),
            "averageDurationSeconds": avg,
            "medianDurationSeconds": med,
            "refreshesPerDay": 0.0,
            "schedule": default_schedule(),
            "refreshHistory": history_rows,
        }
    )
    return health


def apply_refresh_health(
    headers: Dict[str, str],
    context: ExportContext,
    workspaces: List[Dict[str, Any]],
) -> None:
    refreshables_url = f"{POWERBI_BASE}/admin/capacities/refreshables"
    refreshables_rows = pbi_get_paged(
        refreshables_url,
        headers,
        context,
        params={"$top": 1000, "$expand": "capacity,group"},
    )
    refreshables_index: Dict[str, Dict[str, Any]] = {}
    for item in refreshables_rows:
        dataset_id = item.get("id")
        if dataset_id:
            refreshables_index[dataset_id] = item

    for ws in tqdm(workspaces, desc="Refresh health"):
        for model in ws["semanticModels"]:
            dataset_id = model.get("id")
            if not dataset_id:
                model["refreshHealth"] = default_refresh_health()
                continue

            refreshable = refreshables_index.get(dataset_id)
            if refreshable:
                model["refreshHealth"] = refresh_health_from_refreshable(refreshable)
                continue

            if ws.get("capacityTier") == "shared":
                url = f"{POWERBI_BASE}/groups/{ws.get('id')}/datasets/{dataset_id}/refreshes"
                try:
                    resp = api_call_with_retry(
                        url,
                        headers,
                        context,
                        params={"$top": 10},
                    )
                    if resp and isinstance(resp.get("value"), list):
                        history = [history_row_from_group_refresh(x) for x in resp["value"]]
                        model["refreshHealth"] = refresh_health_from_group_history(history)
                    else:
                        model["refreshHealth"] = default_refresh_health(source="unavailable")
                except ApiError as exc:
                    context.write_error(
                        ws.get("id"),
                        ws.get("name"),
                        "group_refreshes",
                        exc.status_code,
                        str(exc),
                    )
                    model["refreshHealth"] = default_refresh_health(source="unavailable")
                except Exception as exc:  # noqa: BLE001
                    context.write_error(
                        ws.get("id"),
                        ws.get("name"),
                        "group_refreshes",
                        None,
                        str(exc),
                    )
                    model["refreshHealth"] = default_refresh_health(source="unavailable")
                continue

            model["refreshHealth"] = default_refresh_health(source="unavailable")


def load_apps(headers: Dict[str, str], context: ExportContext) -> List[Dict[str, Any]]:
    apps_url = f"{POWERBI_BASE}/admin/apps"
    apps = pbi_get_paged(apps_url, headers, context, params={"$top": 5000})
    output: List[Dict[str, Any]] = []
    for app in tqdm(apps, desc="Apps"):
        app_id = app.get("id")
        users: List[Dict[str, Any]] = []
        if app_id:
            users_url = f"{POWERBI_BASE}/admin/apps/{app_id}/users"
            try:
                users_resp = api_call_with_retry(users_url, headers, context)
                for user in (users_resp or {}).get("value", []) or []:
                    users.append(
                        {
                            "identifier": user.get("identifier") or user.get("emailAddress") or "",
                            "displayName": user.get("displayName") or "",
                            "emailAddress": user.get("emailAddress") or "",
                            "appUserAccessRight": user.get("appUserAccessRight") or "",
                            "principalType": user.get("principalType") or "User",
                        }
                    )
            except ApiError as exc:
                context.write_error(None, None, "app_users", exc.status_code, str(exc))
            except Exception as exc:  # noqa: BLE001
                context.write_error(None, None, "app_users", None, str(exc))

        output.append(
            {
                "id": app_id,
                "name": app.get("name"),
                "description": app.get("description") or "",
                "publishedBy": app.get("publishedBy") or "",
                "lastUpdate": app.get("lastUpdate") or app.get("lastUpdatedDateTime"),
                "workspaceId": app.get("workspaceId") or app.get("groupId"),
                "users": users,
                "includedReportIds": app.get("includedReportIds") or [],
            }
        )
    return output


def assign_apps_to_workspaces(workspaces: List[Dict[str, Any]], apps: List[Dict[str, Any]]) -> None:
    workspace_index = {ws["id"]: ws for ws in workspaces if ws.get("id")}
    for app in apps:
        ws_id = app.get("workspaceId")
        if ws_id in workspace_index:
            workspace_index[ws_id]["apps"].append(app)


def load_fabric_items(
    headers: Dict[str, str],
    context: ExportContext,
    workspaces: List[Dict[str, Any]],
) -> None:
    for ws in tqdm(workspaces, desc="Fabric items"):
        ws["fabricItems"] = []
        if not ws.get("fabricEnabled"):
            continue
        ws_id = ws.get("id")
        if not ws_id:
            continue
        url = f"{FABRIC_BASE}/workspaces/{ws_id}/items"
        try:
            items = fabric_get_paged(url, headers, context)
        except ApiError as exc:
            context.write_error(ws_id, ws.get("name"), "fabric_items", exc.status_code, str(exc))
            continue
        except Exception as exc:  # noqa: BLE001
            context.write_error(ws_id, ws.get("name"), "fabric_items", None, str(exc))
            continue

        for item in items:
            item_type = item.get("type")
            if item_type not in ALLOWED_FABRIC_ITEM_TYPES:
                continue
            mapped = {
                "id": item.get("id"),
                "displayName": item.get("displayName") or item.get("name"),
                "description": item.get("description") or "",
                "type": item_type,
                "sensitivityLabel": normalize_sensitivity_label(
                    item.get("sensitivityLabel") or item.get("sensitivityLabelId")
                ),
            }
            if item_type == "Lakehouse" and mapped["id"]:
                detail_url = f"{FABRIC_BASE}/workspaces/{ws_id}/lakehouses/{mapped['id']}"
                detail = api_call_with_retry(detail_url, headers, context)
                if detail and isinstance(detail.get("properties"), dict):
                    properties = detail["properties"]
                    mapped["properties"] = {
                        "oneLakePath": properties.get("oneLakePath"),
                        "sqlEndpointProperties": properties.get("sqlEndpointProperties"),
                    }
            ws["fabricItems"].append(mapped)


def post_scanner_job(
    headers: Dict[str, str],
    context: ExportContext,
    workspace_ids: List[str],
) -> Optional[str]:
    url = f"{POWERBI_BASE}/admin/workspaces/getInfo"
    params = {
        "lineage": "true",
        "datasourceDetails": "true",
        "datasetSchema": "false",
        "datasetExpressions": "false",
    }
    body = {"workspaces": workspace_ids}
    resp = api_call_with_retry(
        url,
        headers,
        context,
        method="POST",
        params=params,
        json_body=body,
    )
    return (resp or {}).get("id")


def poll_scanner_status(
    headers: Dict[str, str],
    context: ExportContext,
    scan_id: str,
    *,
    timeout_seconds: int = 300,
) -> str:
    deadline = time.time() + timeout_seconds
    url = f"{POWERBI_BASE}/admin/workspaces/scanStatus/{scan_id}"
    while time.time() < deadline:
        resp = api_call_with_retry(url, headers, context)
        if not resp:
            return "NotFound"
        status = str(resp.get("status") or "")
        if status.lower() in {"succeeded", "failed"}:
            return status
        time.sleep(5)
    return "TimedOut"


def extract_dataflow_ids(upstream_dataflows: Any) -> List[str]:
    ids: List[str] = []
    for entry in upstream_dataflows or []:
        if isinstance(entry, str):
            ids.append(entry)
        elif isinstance(entry, dict):
            value = entry.get("targetDataflowObjectId") or entry.get("objectId") or entry.get("id")
            if value:
                ids.append(value)
    return ids


def merge_scanner_results(
    workspace_index: Dict[str, Dict[str, Any]],
    scan_payload: Dict[str, Any],
) -> None:
    scanner_workspaces = scan_payload.get("workspaces") or scan_payload.get("value") or []
    for scanned_ws in scanner_workspaces:
        ws_id = scanned_ws.get("id")
        ws = workspace_index.get(ws_id)
        if not ws:
            continue

        datasource_instances = {
            item.get("datasourceId") or item.get("id"): item
            for item in scanned_ws.get("datasourceInstances", []) or []
        }
        models_by_id = {m.get("id"): m for m in ws.get("semanticModels", [])}
        reports_by_id = {r.get("id"): r for r in ws.get("reports", [])}

        for scanned_dataset in scanned_ws.get("datasets", []) or []:
            model = models_by_id.get(scanned_dataset.get("id"))
            if not model:
                continue
            upstream_ids = extract_dataflow_ids(scanned_dataset.get("upstreamDataflows"))
            if upstream_ids:
                model["upstreamDataflows"] = upstream_ids

            if scanned_dataset.get("configuredBy") and not model.get("configuredBy"):
                model["configuredBy"] = scanned_dataset.get("configuredBy")

            if scanned_dataset.get("sensitivityLabel"):
                model["sensitivityLabel"] = normalize_sensitivity_label(scanned_dataset["sensitivityLabel"])

            # Enrich datasource connection details when scanner provides richer instances.
            usages = scanned_dataset.get("datasourceUsages", []) or []
            if usages and model.get("datasources"):
                by_id = {d.get("datasourceId"): d for d in model["datasources"] if d.get("datasourceId")}
                for usage in usages:
                    ds_id = usage.get("datasourceInstanceId") or usage.get("datasourceId")
                    if ds_id in datasource_instances and ds_id in by_id:
                        instance = datasource_instances[ds_id]
                        existing = by_id[ds_id]
                        if instance.get("connectionDetails"):
                            existing["connectionDetails"] = instance.get("connectionDetails")
                        if instance.get("datasourceType"):
                            existing["datasourceType"] = instance.get("datasourceType")

        for scanned_report in scanned_ws.get("reports", []) or []:
            report = reports_by_id.get(scanned_report.get("id"))
            if not report:
                continue
            if scanned_report.get("datasetId"):
                report["datasetId"] = scanned_report.get("datasetId")
            if scanned_report.get("sensitivityLabel"):
                report["sensitivityLabel"] = normalize_sensitivity_label(scanned_report["sensitivityLabel"])


def run_scanner_enrichment(
    headers: Dict[str, str],
    context: ExportContext,
    workspaces: List[Dict[str, Any]],
) -> Tuple[bool, int, int]:
    workspace_ids = [ws["id"] for ws in workspaces if ws.get("id")]
    if not workspace_ids:
        return False, 0, 0

    workspace_index = {ws["id"]: ws for ws in workspaces if ws.get("id")}
    batches = [workspace_ids[i : i + 100] for i in range(0, len(workspace_ids), 100)]
    completed_batches = 0

    for batch in tqdm(batches, desc="Scanner"):
        try:
            scan_id = post_scanner_job(headers, context, batch)
            if not scan_id:
                context.write_error(None, None, "scanner_submit", None, "No scan id returned")
                continue
            status = poll_scanner_status(headers, context, scan_id)
            if status != "Succeeded":
                context.write_error(None, None, "scanner_status", None, f"{scan_id}: {status}")
                continue
            result_url = f"{POWERBI_BASE}/admin/workspaces/scanResult/{scan_id}"
            result = api_call_with_retry(result_url, headers, context)
            if not result:
                context.write_error(None, None, "scanner_result", None, f"{scan_id}: empty response")
                continue
            merge_scanner_results(workspace_index, result)
            completed_batches += 1
        except ApiError as exc:
            context.write_error(None, None, "scanner", exc.status_code, str(exc))
            continue
        except Exception as exc:  # noqa: BLE001
            context.write_error(None, None, "scanner", None, str(exc))
            continue

    return completed_batches > 0, len(workspace_ids), len(batches)


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Export Power BI/Fabric tenant metadata.")
    parser.add_argument("--output-dir", default="./exports", help="Output folder")
    parser.add_argument("--tenant-id", help="Azure AD tenant ID")
    parser.add_argument("--client-id", help="App registration client ID")
    parser.add_argument("--client-secret", help="Client secret for service principal auth")
    parser.add_argument("--include-personal", action="store_true", help="Include PersonalGroup workspaces")
    parser.add_argument("--include-deleted", action="store_true", help="Include deleted workspaces")
    parser.add_argument("--no-fabric", action="store_true", help="Skip Fabric items API calls")
    parser.add_argument("--no-scanner", action="store_true", help="Skip scanner enrichment")
    parser.add_argument("--workspace-id", help="Export a single workspace only")
    parser.add_argument("--verbose", action="store_true", help="Print each API request URL")
    return parser


def count_models_by_refresh_source(workspaces: List[Dict[str, Any]]) -> Dict[str, int]:
    counts = {"refreshables_api": 0, "group_endpoint": 0, "unavailable": 0}
    for ws in workspaces:
        for model in ws["semanticModels"]:
            source = model.get("refreshHealth", {}).get("source") or "unavailable"
            counts[source] = counts.get(source, 0) + 1
    return counts


def print_completion_summary(
    *,
    context: ExportContext,
    workspaces: List[Dict[str, Any]],
    scanner_status: str,
    scanner_workspace_count: int,
    scanner_batches: int,
    duration_seconds_total: float,
    output_path: Path,
) -> None:
    tier_counts = {"fabric": 0, "premium": 0, "shared": 0, "embedded": 0}
    reports = 0
    models = 0
    dataflows = 0
    fabric_items = 0
    apps = 0
    for ws in workspaces:
        tier = ws.get("capacityTier", "shared")
        tier_counts[tier] = tier_counts.get(tier, 0) + 1
        reports += len(ws.get("reports", []))
        models += len(ws.get("semanticModels", []))
        dataflows += len(ws.get("dataflows", []))
        fabric_items += len(ws.get("fabricItems", []))
        apps += len(ws.get("apps", []))

    refresh_sources = count_models_by_refresh_source(workspaces)
    minutes = int(duration_seconds_total // 60)
    seconds = int(duration_seconds_total % 60)

    print("✓ Export complete")
    print(
        f"  Workspaces      : {len(workspaces)} total "
        f"({tier_counts.get('fabric', 0)} fabric, {tier_counts.get('premium', 0)} premium, "
        f"{tier_counts.get('shared', 0)} shared, {tier_counts.get('embedded', 0)} embedded) "
        f"- {context.error_count} errors"
    )
    print(
        f"  Semantic models : {models} ({refresh_sources.get('refreshables_api', 0)} refresh health via "
        f"Refreshables API, {refresh_sources.get('group_endpoint', 0)} via group endpoint, "
        f"{refresh_sources.get('unavailable', 0)} unavailable/shared)"
    )
    print(f"  Reports         : {reports}")
    print(f"  Dataflows       : {dataflows}")
    print(f"  Fabric items    : {fabric_items} across {tier_counts.get('fabric', 0)} workspaces")
    print(f"  Apps            : {apps}")
    print(
        f"  Scanner API     : {scanner_status} "
        f"({scanner_workspace_count} workspaces, {scanner_batches} batches)"
    )
    print(f"  Duration        : {minutes}m {seconds}s")
    print(f"  Errors logged   : {context.errors_log_path.as_posix()}")
    print(f"  Output          : {output_path.as_posix()}")


def main() -> int:
    start_ts = time.time()
    parser = build_arg_parser()
    args = parser.parse_args()

    load_dotenv()
    tenant_id = args.tenant_id or os.getenv("TENANT_ID")
    client_id = args.client_id or os.getenv("CLIENT_ID")
    client_secret = args.client_secret if args.client_secret is not None else os.getenv("CLIENT_SECRET")

    if not tenant_id or not client_id:
        parser.error("TENANT_ID and CLIENT_ID are required (via CLI args or .env).")

    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    today = date.today().isoformat()
    errors_log_path = output_dir / f"errors-{today}.log"
    context = ExportContext(verbose=args.verbose, output_dir=output_dir, errors_log_path=errors_log_path)

    access_token, exported_by = authenticate(tenant_id, client_id, client_secret)
    headers = {"Authorization": f"Bearer {access_token}"}

    capacities = load_capacities(headers, context)
    capacity_index = {cap.get("id"): cap for cap in capacities if cap.get("id")}

    workspaces = load_workspaces(
        headers,
        context,
        include_personal=args.include_personal,
        include_deleted=args.include_deleted,
        workspace_id=args.workspace_id,
    )

    for ws in workspaces:
        ws["capacityTier"] = get_workspace_tier(ws, capacity_index)
        ws["fabricEnabled"] = ws["capacityTier"] == "fabric"

    load_datasources_for_models(headers, context, workspaces)
    apply_refresh_health(headers, context, workspaces)

    apps = load_apps(headers, context)
    assign_apps_to_workspaces(workspaces, apps)

    fabric_api_called = not args.no_fabric
    if not args.no_fabric:
        load_fabric_items(headers, context, workspaces)

    scanner_workspace_count = 0
    scanner_batches = 0
    scanner_enriched = False
    scanner_status_text = "Skipped (--no-scanner)"
    if not args.no_scanner:
        scanner_enriched, scanner_workspace_count, scanner_batches = run_scanner_enrichment(
            headers, context, workspaces
        )
        scanner_status_text = "Succeeded" if scanner_enriched else "Failed/Skipped"

    snapshot = {
        "meta": {
            "exportedAt": utc_now_iso(),
            "exportedBy": exported_by,
            "tenantId": tenant_id,
            "tenantName": os.getenv("TENANT_NAME") or tenant_id,
            "schemaVersion": SCHEMA_VERSION,
            "scannerEnriched": scanner_enriched,
            "fabricApiCalled": fabric_api_called,
        },
        "capacities": capacities,
        "workspaces": workspaces,
    }

    output_path = output_dir / f"tenant-snapshot-{today}.json"
    with output_path.open("w", encoding="utf-8") as handle:
        json.dump(snapshot, handle, indent=2)
        handle.write("\n")

    elapsed = time.time() - start_ts
    print_completion_summary(
        context=context,
        workspaces=workspaces,
        scanner_status=scanner_status_text,
        scanner_workspace_count=scanner_workspace_count,
        scanner_batches=scanner_batches,
        duration_seconds_total=elapsed,
        output_path=output_path,
    )
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("Interrupted.", file=sys.stderr)
        sys.exit(130)
    except Exception as exc:  # noqa: BLE001
        print(f"Export failed: {exc}", file=sys.stderr)
        sys.exit(1)
