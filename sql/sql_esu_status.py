"""Export SQL Server Extended Security Updates inventories to Excel.

Includes all detected SQL Server releases on Azure Virtual Machines and SQL
Server enabled by Azure Arc by default. Use an ``--only-*`` option to select
one inventory.

Prerequisite: sign in with ``az login`` or ``Connect-AzAccount`` for the tenant
to inventory.
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from time import perf_counter
from typing import Any

from azure.core.credentials import TokenCredential
from azure.core.exceptions import HttpResponseError
from azure.mgmt.compute import ComputeManagementClient
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.logging import RichHandler
from rich.progress import BarColumn, MofNCompleteColumn, Progress, TextColumn, TimeElapsedColumn

from core.azure_resource_graph import run_graph_query
from core.azure_auth import add_auth_arguments, create_auth_context
from core.business_entity import get_business_entity_mapping
from core.compute_skus import list_vm_skus


REPORT_CONSOLE = Console(stderr=True)

SQL_VM_QUERY_TEMPLATE = """
resources
| where type =~ 'microsoft.sqlvirtualmachine/sqlvirtualmachines'
| extend
    version = tostring(properties.sqlImageOffer),
    edition = tostring(properties.sqlImageSku),
    licenseType = tostring(properties.sqlServerLicenseType),
    sqlObjectProvisioningState = tostring(properties.provisioningState),
    sqlObjectEnableAutomaticUpgrade = properties.enableAutomaticUpgrade,
    sqlManagement = tostring(properties.sqlManagement),
    vmResourceId = tolower(tostring(properties.virtualMachineResourceId))
| extend vmName = tostring(split(vmResourceId, '/')[-1])
| join kind=leftouter (
    resources
    | where type =~ 'microsoft.compute/virtualmachines'
    | project
        computeVmResourceId = tolower(id),
        vmSize = tostring(properties.hardwareProfile.vmSize),
        identityType = tostring(identity.type)
) on $left.vmResourceId == $right.computeVmResourceId
| join kind=inner (
    resourcecontainers
    | where type =~ 'microsoft.resources/subscriptions'
    | where properties.state =~ 'Enabled'
    | project
        joinedSubscriptionId = subscriptionId,
        subscriptionName = name,
        subscriptionQuotaId = tostring(properties.subscriptionPolicies.quotaId)
) on $left.subscriptionId == $right.joinedSubscriptionId
| project
    sqlVmResourceId = id,
    name,
    location,
    subscriptionName,
    subscriptionId,
    subscriptionQuotaId,
    resourceGroup,
    version,
    edition,
    licenseType,
    vmResourceId,
    vmName,
    vmSize,
    identityType,
    systemAssignedIdentity = iff(isempty(computeVmResourceId), "", iff(identityType contains "SystemAssigned", "true", "false")),
    sqlManagement,
    sqlObjectProvisioningState,
    sqlObjectEnableAutomaticUpgrade
| order by subscriptionId asc, resourceGroup asc, name asc
""".strip()

SQL_IAAS_EXTENSION_QUERY = """
resources
| where type =~ 'microsoft.compute/virtualmachines/extensions'
| where properties.publisher =~ 'Microsoft.SqlServer.Management'
| where properties.type =~ 'SqlIaaSAgent'
| extend vmResourceId = tolower(substring(id, 0, indexof(tolower(id), '/extensions/')))
| project
    vmResourceId, subscriptionId, resourceGroup, location,
    extensionResourceId = id,
    extensionName = tostring(split(id, '/')[-1])
| join kind=leftouter (
    resources
    | where type =~ 'microsoft.compute/virtualmachines'
    | project
        computeVmResourceId = tolower(id),
        vmName = name,
        vmSize = tostring(properties.hardwareProfile.vmSize),
        identityType = tostring(identity.type)
) on $left.vmResourceId == $right.computeVmResourceId
| join kind=inner (
    resourcecontainers
    | where type =~ 'microsoft.resources/subscriptions'
    | where properties.state =~ 'Enabled'
    | project
        joinedSubscriptionId = subscriptionId,
        subscriptionName = name,
        subscriptionQuotaId = tostring(properties.subscriptionPolicies.quotaId)
) on $left.subscriptionId == $right.joinedSubscriptionId
| project
    vmResourceId, vmName, subscriptionId, subscriptionName, subscriptionQuotaId,
    resourceGroup, location, vmSize, identityType, extensionResourceId, extensionName,
    systemAssignedIdentity = iff(isempty(computeVmResourceId), "", iff(identityType contains "SystemAssigned", "true", "false"))
| order by subscriptionId asc, resourceGroup asc, vmName asc
""".strip()

AZURE_VM_SQL_QUERY = """
resources
| where type =~ 'microsoft.azurearcdata/sqlserverinstances'
| extend hostResourceId = tolower(tostring(properties.containerResourceId))
| where hostResourceId contains '/providers/microsoft.compute/virtualmachines/'
| join kind=inner (
    resourcecontainers
    | where type =~ 'microsoft.resources/subscriptions'
    | where properties.state =~ 'Enabled'
    | project
        joinedSubscriptionId = subscriptionId,
        subscriptionName = name,
        subscriptionQuotaId = tostring(properties.subscriptionPolicies.quotaId)
) on $left.subscriptionId == $right.joinedSubscriptionId
| project
    subscriptionName,
    subscriptionId,
    subscriptionQuotaId,
    resourceGroup,
    hostResourceId,
    instanceResourceId = id,
    instanceName = tostring(properties.instanceName),
    serviceType = tostring(properties.serviceType),
    sqlVersion = tostring(properties.version),
    currentVersion = tostring(properties.currentVersion),
    patchLevel = tostring(properties.patchLevel),
    edition = tostring(properties.edition),
    licenseType = tostring(properties.licenseType),
    vCoreCount = toint(properties.vCore),
    instanceCoreCount = toint(properties.cores),
    lastInventoryUploadTime = tostring(properties.lastInventoryUploadTime)
| order by subscriptionId asc, resourceGroup asc, instanceName asc
""".strip()

ARC_SERVER_QUERY = """
resources
| where type =~ 'microsoft.hybridcompute/machines'
| extend hostResourceId = tolower(id)
| join kind=inner (
    resourcecontainers
    | where type =~ 'microsoft.resources/subscriptions'
    | where properties.state =~ 'Enabled'
    | project
        joinedSubscriptionId = subscriptionId,
        subscriptionName = name,
        subscriptionQuotaId = tostring(properties.subscriptionPolicies.quotaId)
) on $left.subscriptionId == $right.joinedSubscriptionId
| project
    subscriptionName,
    subscriptionId,
    subscriptionQuotaId,
    resourceGroup,
    machineName = name,
    location,
    machineKind = kind,
    machineStatus = tostring(properties.status),
    arcAgentVersion = tostring(properties.agentVersion),
    osName = tostring(properties.osName),
    osVersion = tostring(properties.osVersion),
    osSku = tostring(properties.osSku),
    cloudProvider = tostring(properties.cloudMetadata.provider),
    manufacturer = tostring(properties.detectedProperties.manufacturer),
    model = tostring(properties.detectedProperties.model),
    physicalCoreCount = toint(properties.detectedProperties.coreCount),
    logicalCoreCount = toint(properties.detectedProperties.logicalCoreCount),
    hostResourceId
| order by subscriptionId asc, resourceGroup asc, machineName asc
""".strip()

ARC_SQL_QUERY = """
resources
| where type =~ 'microsoft.azurearcdata/sqlserverinstances'
| extend
    hostResourceId = tolower(tostring(properties.containerResourceId)),
    sqlVersion = tostring(properties.version),
    edition = tostring(properties.edition)
| where hostResourceId contains '/providers/microsoft.hybridcompute/machines/'
| join kind=inner (
    resourcecontainers
    | where type =~ 'microsoft.resources/subscriptions'
    | where properties.state =~ 'Enabled'
    | project
        joinedSubscriptionId = subscriptionId,
        subscriptionName = name,
        subscriptionQuotaId = tostring(properties.subscriptionPolicies.quotaId)
) on $left.subscriptionId == $right.joinedSubscriptionId
| project
    subscriptionName,
    subscriptionId,
    subscriptionQuotaId,
    resourceGroup,
    hostResourceId,
    instanceResourceId = id,
    instanceName = tostring(properties.instanceName),
    serviceType = tostring(properties.serviceType),
    sqlVersion,
    currentVersion = tostring(properties.currentVersion),
    patchLevel = tostring(properties.patchLevel),
    edition,
    licenseType = tostring(properties.licenseType),
    vCoreCount = toint(properties.vCore),
    instanceCoreCount = toint(properties.cores),
    lastInventoryUploadTime = tostring(properties.lastInventoryUploadTime)
| order by subscriptionId asc, resourceGroup asc, instanceName asc
""".strip()

ARC_SQL_EXTENSION_QUERY = """
resources
| where type =~ 'microsoft.hybridcompute/machines/extensions'
| where name =~ 'WindowsAgent.SqlServer'
| extend hostResourceId = tolower(substring(id, 0, indexof(id, '/extensions/')))
| project
    hostResourceId,
    typeHandlerVersion = tostring(properties.typeHandlerVersion),
    settings = properties.settings,
    statusMessage = tostring(properties.instanceView.status.message)
| order by hostResourceId asc
""".strip()


def _parse_pricing_currency(value: str) -> str:
    currency = value.strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", currency):
        raise argparse.ArgumentTypeError(
            "pricing currency must be a three-letter code, for example USD or EUR"
        )
    return currency


def _format_decimal(value: Decimal) -> str:
    return format(value.normalize(), "f")


def _add_pricing_context(
    rows: list[dict[str, str]], currency: str
) -> None:
    for row in rows:
        row["esuPricingCurrency"] = currency


RETAIL_PRICES_URL = "https://prices.azure.com/api/retail/prices"
ESU_PRICING_PRODUCT = "Azure Arc-enabled SQL Server - Arc-enabled servers"
ESU_ESTIMATION_HOURS = Decimal("730")
ESU_SKUS = {
    ("Azure VM", "2016", "Standard"): "Std edition - Azure ESU 2016",
    ("Azure VM", "2016", "Enterprise"): "Ent edition - Azure ESU 2016",
    ("Arc", "2014", "Standard"): "Std edition - ESU 2014",
    ("Arc", "2014", "Enterprise"): "Ent edition - ESU 2014",
    ("Arc", "2016", "Standard"): "Std edition - ESU 2016",
    ("Arc", "2016", "Enterprise"): "Ent edition - ESU 2016",
}


def _fetch_esu_retail_prices(currency: str) -> dict[tuple[str, str], dict[str, Any]]:
    query = urllib.parse.urlencode(
        {
            "$filter": f"productName eq '{ESU_PRICING_PRODUCT}'",
            "currencyCode": currency,
        }
    )
    url: str | None = f"{RETAIL_PRICES_URL}?{query}"
    current: dict[tuple[str, str], dict[str, Any]] = {}
    wanted = set(ESU_SKUS.values())
    now = datetime.now(timezone.utc)
    while url:
        request = urllib.request.Request(url, headers={"User-Agent": "az-toolbox"})
        with urllib.request.urlopen(request, timeout=60) as response:
            payload = json.load(response)
        for item in payload.get("Items", []):
            sku_name = str(item.get("skuName", ""))
            price_type = str(item.get("type", ""))
            effective_text = str(item.get("effectiveStartDate", ""))
            if (
                sku_name not in wanted
                or price_type not in {"Consumption", "DevTestConsumption"}
                or item.get("armRegionName") != "Global"
                or not effective_text
            ):
                continue
            effective = datetime.fromisoformat(effective_text.replace("Z", "+00:00"))
            key = (sku_name, price_type)
            if effective <= now and (
                key not in current
                or effective_text > str(current[key].get("effectiveStartDate", ""))
            ):
                current[key] = item
        url = payload.get("NextPageLink")
    return current


def _eligible_pricing_configurations(record: dict[str, Any]) -> list[tuple[str, str]]:
    by_year: dict[str, str] = {}
    for edition, year in re.findall(
        r"\b(Standard|Enterprise)\s+(2014|2016)\b",
        str(record.get("esuEligibleConfigurations", "")),
        re.IGNORECASE,
    ):
        normalized_edition = edition.title()
        if normalized_edition == "Enterprise" or year not in by_year:
            by_year[year] = normalized_edition
    return [(year, by_year[year]) for year in sorted(by_year)]


def _decimal_or_none(value: Any) -> Decimal | None:
    try:
        result = Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None
    return result if result.is_finite() else None


def _price_host_configurations(
    deployment_type: str,
    host: dict[str, Any],
    instance_rows: list[dict[str, Any]],
    prices: dict[tuple[str, str], dict[str, Any]],
    currency: str,
) -> list[dict[str, Any]]:
    configurations = _eligible_pricing_configurations(host)
    cores = _decimal_or_none(
        host.get("esuMeteredCoreCount", host.get("esuBillableCoreCount", ""))
    )
    offer_type = str(host.get("subscriptionOfferType", "Unknown"))
    dev_test = offer_type in {"Dev/Test", "Visual Studio"}
    active_physical_license = (
        deployment_type == "Arc"
        and str(host.get("useEsuPhysicalCoreLicense", "")).lower() == "true"
        and str(host.get("applicableEsuLicenseCount", "") or "0") != "0"
    )
    instance_ids_by_year: dict[str, set[str]] = {}
    for instance in instance_rows:
        if str(instance.get("esuEligible", "")).lower() != "true":
            continue
        year = _sql_year(instance)
        instance_id = str(instance.get("instanceResourceId", ""))
        if year and instance_id:
            instance_ids_by_year.setdefault(year, set()).add(instance_id.lower())

    lines: list[dict[str, Any]] = []
    for year, edition in configurations:
        sku_name = ESU_SKUS.get((deployment_type, year, edition))
        consumption = prices.get((sku_name, "Consumption")) if sku_name else None
        selected_type = "DevTestConsumption" if dev_test else "Consumption"
        selected = prices.get((sku_name, selected_type)) if sku_name else None
        treatment = "Paid"
        chargeable = "true"
        status = "Resolved"

        if deployment_type == "Azure VM" and year == "2014":
            treatment = "Free Azure VM benefit"
            chargeable = "false"
            status = "Free - no retail meter"
            selected = None
        elif active_physical_license:
            treatment = "Physical-core license"
            chargeable = "false"
            status = "Excluded - centrally licensed"
            selected = None
        elif dev_test:
            treatment = "Dev/Test included"
            chargeable = "false"
        elif offer_type == "Unknown":
            treatment = "Unknown"
            chargeable = "unknown"
            status = "Unknown subscription offer"
            selected = None

        retail_rate = (
            _decimal_or_none(consumption.get("retailPrice")) if consumption else None
        )
        effective_rate = (
            Decimal("0")
            if treatment == "Free Azure VM benefit"
            else _decimal_or_none(selected.get("retailPrice")) if selected else None
        )
        if cores is None:
            status = "Missing metered core count"
        elif treatment not in {"Free Azure VM benefit", "Physical-core license", "Unknown"} and selected is None:
            status = "Retail price not found"

        retail_cost = (
            retail_rate * cores * ESU_ESTIMATION_HOURS
            if retail_rate is not None and cores is not None
            else None
        )
        estimated_cost = (
            effective_rate
            * cores
            * ESU_ESTIMATION_HOURS
            if effective_rate is not None and cores is not None
            else None
        )
        lines.append(
            {
                "deploymentType": deployment_type,
                "sqlVersion": year,
                "pricingEdition": edition,
                "chargeTreatment": treatment,
                "esuChargeable": chargeable,
                "hostId": str(
                    host.get("vmResourceId") or host.get("hostResourceId") or ""
                ).lower(),
                "subscriptionId": str(host.get("subscriptionId", "")),
                "subscriptionName": str(host.get("subscriptionName", "")),
                "businessEntity": str(host.get("businessEntity", "")),
                "instanceIds": instance_ids_by_year.get(year, set()),
                "meteredCoreCount": cores,
                "retailHourlyRatePerCore": retail_rate,
                "effectiveHourlyRatePerCore": effective_rate,
                "retailMonthlyCost": retail_cost,
                "estimatedMonthlyCost": estimated_cost,
                "currency": currency,
                "skuName": sku_name or "",
                "priceType": selected_type,
                "estimationHours": ESU_ESTIMATION_HOURS,
                "pricingStatus": status,
                "pricingEffectiveDate": (
                    str(selected.get("effectiveStartDate", "")) if selected else ""
                ),
                "pricingMeterId": str(selected.get("meterId", "")) if selected else "",
            }
        )
    return lines


def _sum_decimals(values: list[Decimal | None]) -> Decimal | None:
    present = [value for value in values if value is not None]
    return sum(present, Decimal("0")) if present else None


def _decimal_text(value: Decimal | None) -> str:
    return _format_decimal(value) if value is not None else ""


def _apply_pricing_to_hosts(
    deployment_type: str,
    host_rows: list[dict[str, str]],
    instance_rows: list[dict[str, str]],
    prices: dict[tuple[str, str], dict[str, Any]],
    currency: str,
) -> list[dict[str, Any]]:
    _add_pricing_context(host_rows, currency)
    instances_by_host: dict[str, list[dict[str, str]]] = {}
    for instance in instance_rows:
        host_id = str(instance.get("hostResourceId", "")).lower()
        instances_by_host.setdefault(host_id, []).append(instance)

    lines: list[dict[str, Any]] = []
    for host in host_rows:
        host_id = str(
            host.get("vmResourceId") or host.get("hostResourceId") or ""
        ).lower()
        host_lines = _price_host_configurations(
            deployment_type,
            host,
            instances_by_host.get(host_id, []),
            prices,
            currency,
        )
        lines.extend(host_lines)
        host["esuMeteredConfigurations"] = "; ".join(
            f"{line['pricingEdition']} {line['sqlVersion']}" for line in host_lines
        )
        host["esuChargeable"] = _summary(
            [str(line["esuChargeable"]) for line in host_lines]
        )
        host["esuChargeTreatment"] = _summary(
            [str(line["chargeTreatment"]) for line in host_lines]
        )
        host["esuRetailHourlyRatePerCore"] = _decimal_text(
            _sum_decimals([line["retailHourlyRatePerCore"] for line in host_lines])
        )
        host["esuEffectiveHourlyRatePerCore"] = _decimal_text(
            _sum_decimals([line["effectiveHourlyRatePerCore"] for line in host_lines])
        )
        host["esuEstimationHours"] = (
            _format_decimal(ESU_ESTIMATION_HOURS) if host_lines else ""
        )
        host["esuRetailMonthlyCost"] = _decimal_text(
            _sum_decimals([line["retailMonthlyCost"] for line in host_lines])
        )
        host["esuEstimatedMonthlyCost"] = _decimal_text(
            _sum_decimals([line["estimatedMonthlyCost"] for line in host_lines])
        )
        host["esuPricingEffectiveDates"] = "; ".join(
            sorted(
                {
                    str(line["pricingEffectiveDate"])
                    for line in host_lines
                    if line["pricingEffectiveDate"]
                }
            )
        )
        host["esuPricingMeterIds"] = "; ".join(
            sorted(
                {
                    str(line["pricingMeterId"])
                    for line in host_lines
                    if line["pricingMeterId"]
                }
            )
        )
        host["esuPricingStatus"] = _summary(
            [str(line["pricingStatus"]) for line in host_lines]
        )
    return lines


def _build_cost_summary_rows(
    lines: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    groups: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}
    for line in lines:
        key = (
            str(line["deploymentType"]),
            str(line["sqlVersion"]),
            str(line["pricingEdition"]),
            str(line["chargeTreatment"]),
            str(line["pricingStatus"]),
        )
        group = groups.setdefault(
            key,
            {
                "hostIds": set(),
                "instanceIds": set(),
                "meteredCoreCount": Decimal("0"),
                "retailMonthlyCost": Decimal("0"),
                "estimatedMonthlyCost": Decimal("0"),
                "retailCostResolved": False,
                "estimatedCostResolved": False,
                "pricingEffectiveDates": set(),
                "pricingMeterIds": set(),
                "retailRates": set(),
                "effectiveRates": set(),
                "currency": line["currency"],
                "estimationHours": line["estimationHours"],
            },
        )
        if line["hostId"]:
            group["hostIds"].add(line["hostId"])
        group["instanceIds"].update(line["instanceIds"])
        if line["meteredCoreCount"] is not None:
            group["meteredCoreCount"] += line["meteredCoreCount"]
        for source, resolved_flag in (
            ("retailMonthlyCost", "retailCostResolved"),
            ("estimatedMonthlyCost", "estimatedCostResolved"),
        ):
            if line[source] is not None:
                group[source] += line[source]
                group[resolved_flag] = True
        if line["retailHourlyRatePerCore"] is not None:
            group["retailRates"].add(line["retailHourlyRatePerCore"])
        if line["effectiveHourlyRatePerCore"] is not None:
            group["effectiveRates"].add(line["effectiveHourlyRatePerCore"])
        if line["pricingEffectiveDate"]:
            group["pricingEffectiveDates"].add(line["pricingEffectiveDate"])
        if line["pricingMeterId"]:
            group["pricingMeterIds"].add(line["pricingMeterId"])

    rows: list[dict[str, Any]] = []
    for key, group in sorted(groups.items()):
        deployment, version, edition, treatment, status = key
        retail_cost = (
            group["retailMonthlyCost"] if group["retailCostResolved"] else None
        )
        estimated_cost = (
            group["estimatedMonthlyCost"]
            if group["estimatedCostResolved"]
            else None
        )
        rows.append(
            {
                "deploymentType": deployment,
                "sqlVersion": version,
                "pricingEdition": edition,
                "chargeTreatment": treatment,
                "pricingStatus": status,
                "hostCount": len(group["hostIds"]),
                "instanceCount": len(group["instanceIds"]),
                "meteredCoreCount": group["meteredCoreCount"],
                "retailHourlyRatePerCore": _summary(
                    [_decimal_text(value) for value in group["retailRates"]]
                ),
                "effectiveHourlyRatePerCore": _summary(
                    [_decimal_text(value) for value in group["effectiveRates"]]
                ),
                "retailMonthlyCost": retail_cost,
                "estimatedMonthlyCost": estimated_cost,
                "currency": group["currency"],
                "estimationHours": group["estimationHours"],
                "pricingEffectiveDates": "; ".join(
                    sorted(group["pricingEffectiveDates"])
                ),
                "pricingMeterIds": "; ".join(sorted(group["pricingMeterIds"])),
            }
        )
    return rows


def _lifecycle_status(version: str, as_of: date | None = None) -> str:
    lifecycle = SQL_SERVER_LIFECYCLE.get(version)
    if lifecycle is None:
        return "Lifecycle information unavailable"
    current_date = as_of or date.today()
    release_date = lifecycle["releaseDate"]
    mainstream_end = lifecycle["mainstreamEndDate"]
    extended_end = lifecycle["extendedEndDate"]
    esu_end = lifecycle["esuEndDate"]
    if current_date < release_date:
        return "Not released"
    if current_date <= mainstream_end:
        return "Mainstream support"
    if current_date <= extended_end:
        return "Extended support"
    if isinstance(esu_end, date) and current_date <= esu_end:
        return "Extended Security Updates"
    return "Out of support"


def _record_sql_years(record: dict[str, Any]) -> set[str]:
    values = (
        record.get("sqlVersion", ""),
        record.get("sqlConfigurations", ""),
    )
    return {
        year
        for value in values
        for year in re.findall(r"(?<!\d)(20\d{2})(?!\d)", str(value or ""))
    }


def _build_inventory_summary_rows(
    azure_vm_rows: list[dict[str, str]],
    azure_vm_instance_rows: list[dict[str, str]],
    arc_server_rows: list[dict[str, str]],
    arc_instance_rows: list[dict[str, str]],
    pricing_lines: list[dict[str, Any]],
    currency: str,
) -> list[dict[str, Any]]:
    prices_by_configuration = {
        (
            str(line["deploymentType"]), str(line["hostId"]).lower(),
            str(line["sqlVersion"]), str(line["pricingEdition"]).title(),
        ): line
        for line in pricing_lines
    }
    groups: dict[tuple[str, str, str, str, str], dict[str, Any]] = {}

    def inventory_group(
        deployment: str, host_id: str, version: str, edition: str,
    ) -> dict[str, Any]:
        line = prices_by_configuration.get((deployment, host_id, version, edition))
        key = (
            deployment, version, edition,
            str(line["chargeTreatment"]) if line else "Not applicable",
            str(line["pricingStatus"]) if line else "No current ESU estimate",
        )
        group = groups.setdefault(key, {
            "hostIds": set(), "instanceIds": set(), "fallbackCounts": {},
            "unknownInstanceCount": False,
        })
        if host_id:
            group["hostIds"].add(host_id)
        return group

    for deployment_type, host_rows, instance_rows, host_id_field in (
        ("Azure VM", azure_vm_rows, azure_vm_instance_rows, "vmResourceId"),
        ("Arc", arc_server_rows, arc_instance_rows, "hostResourceId"),
    ):
        discovered_by_host: dict[str, set[tuple[str, str]]] = {}
        conflicting_hosts = {
            str(host.get(host_id_field, "")).lower()
            for host in host_rows if host.get("inventoryConflict") == "true"
        }
        for instance in instance_rows:
            host_id = str(instance.get("hostResourceId", "")).lower()
            if host_id in conflicting_hosts:
                continue
            version = _sql_year(instance) or "Unknown"
            edition = str(instance.get("edition") or "Unknown").strip().title()
            discovered_by_host.setdefault(host_id, set()).add((version, edition))
            group = inventory_group(deployment_type, host_id, version, edition)
            instance_id = str(instance.get("instanceResourceId", "")).lower()
            if instance_id:
                group["instanceIds"].add(instance_id)
            else:
                group["unknownInstanceCount"] = True

        for host in host_rows:
            host_id = str(host.get(host_id_field, "")).lower()
            configurations: set[tuple[str, str]] = set()
            for configuration in str(host.get("sqlConfigurations", "")).split(";"):
                configuration = configuration.strip()
                if not configuration:
                    continue
                version = _extract_sql_year(configuration) or "Unknown"
                edition = (
                    configuration.replace(version, "").strip()
                    if version in configuration else str(host.get("edition") or "Unknown")
                )
                configurations.add((version, edition.title() or "Unknown"))
            if not configurations:
                configurations = {
                    (version, str(host.get("edition") or "Unknown").strip().title())
                    for version in _record_sql_years(host) or {"Unknown"}
                }
            discovered = discovered_by_host.get(host_id, set())
            for version, edition in configurations - discovered:
                group = inventory_group(deployment_type, host_id, version, edition)
                count = None
                raw_count = host.get("sqlInstanceCount", "")
                if len(configurations) == 1 and not discovered and raw_count not in ("", None):
                    try:
                        count = int(raw_count)
                        if count < 0:
                            raise ValueError("negative instance count")
                    except (TypeError, ValueError):
                        logging.warning(
                            "Invalid SQL instance count for %s: %r", host_id, raw_count,
                        )
                        count = None
                group["fallbackCounts"][host_id] = count

    rows_by_key = {
        (
            str(row["deploymentType"]), str(row["sqlVersion"]),
            str(row["pricingEdition"]), str(row["chargeTreatment"]),
            str(row["pricingStatus"]),
        ): {**row, "hostCount": 0, "instanceCount": ""}
        for row in _build_cost_summary_rows(pricing_lines)
    }
    for key, group in groups.items():
        deployment_type, version, edition, treatment, status = key
        row = rows_by_key.setdefault(key, {
            "deploymentType": deployment_type,
            "sqlVersion": version,
            "pricingEdition": edition,
            "chargeTreatment": treatment,
            "pricingStatus": status,
            "meteredCoreCount": "",
            "retailHourlyRatePerCore": "",
            "effectiveHourlyRatePerCore": "",
            "retailMonthlyCost": "",
            "estimatedMonthlyCost": "",
            "currency": currency,
            "estimationHours": "",
            "pricingEffectiveDates": "",
            "pricingMeterIds": "",
        })
        row["hostCount"] = len(group["hostIds"])
        fallback_counts = list(group["fallbackCounts"].values())
        row["instanceCount"] = (
            ""
            if group["unknownInstanceCount"] or None in fallback_counts
            else len(group["instanceIds"]) + sum(fallback_counts)
        )
    for key in rows_by_key.keys() - groups.keys():
        logging.warning("No matching inventory for SQL pricing summary: %s", key)
    return [rows_by_key[key] for key in sorted(rows_by_key)]


def _build_estimate_gap_rows(
    azure_vm_rows: list[dict[str, str]],
    arc_server_rows: list[dict[str, str]],
    lines: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    lines_by_host: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for line in lines:
        key = (str(line["deploymentType"]), str(line["hostId"]).lower())
        lines_by_host.setdefault(key, []).append(line)

    hosts_by_reason: dict[tuple[str, str], set[str]] = {}
    for deployment_type, host_rows, id_field in (
        ("Azure VM", azure_vm_rows, "vmResourceId"),
        ("Arc", arc_server_rows, "hostResourceId"),
    ):
        for host in host_rows:
            host_id = str(host.get(id_field, "")).lower()
            eligibility = str(host.get("esuEligible", "")).lower()
            reasons: set[str] = set()
            if eligibility == "unknown":
                reasons.add(
                    "SQL instance discovery unavailable"
                    if host.get("sqlInstanceDiscoveryStatus") == "No instances discovered"
                    else "SQL version or edition unknown"
                )
            elif eligibility == "true":
                host_lines = lines_by_host.get((deployment_type, host_id), [])
                if not host_lines:
                    reasons.add("Eligible pricing configuration unavailable")
                for line in host_lines:
                    if (
                        line.get("estimatedMonthlyCost") is None
                        and line.get("chargeTreatment") != "Physical-core license"
                    ):
                        reasons.add(
                            str(line.get("pricingStatus") or "Cost inputs unresolved")
                        )
            if reasons:
                reason = "; ".join(sorted(reasons))
                hosts_by_reason.setdefault((deployment_type, reason), set()).add(
                    host_id
                )

    return [
        {
            "deploymentType": deployment_type,
            "reason": reason,
            "hostCount": len(host_ids),
        }
        for (deployment_type, reason), host_ids in sorted(hosts_by_reason.items())
    ]


ARC_ESU_LICENSE_QUERY = """
resources
| where type =~ 'microsoft.azurearcdata/sqlserveresulicenses'
| project
    id,
    name,
    subscriptionId,
    resourceGroup,
    scopeType = tostring(properties.scopeType),
    activationState = tostring(properties.activationState),
    version = tostring(properties.version),
    billingPlan = tostring(properties.billingPlan),
    physicalCores = toint(properties.physicalCores)
| order by id asc
""".strip()

CSV_FIELDS = [
    "subscriptionName",
    "subscriptionId",
    "subscriptionOfferType",
    "resourceGroup",
    "name",
    "location",
    "registeredImageVersion",
    "runtimeSqlVersion",
    "registeredImageEdition",
    "licenseType",
    "vmSize",
    "vcpuCount",
    "availableVcpuCount",
    "esuMeteredCoreCount",
    "esuPricingCurrency",
    "esuChargeable",
    "esuChargeTreatment",
    "esuMeteredConfigurations",
    "esuRetailHourlyRatePerCore",
    "esuEffectiveHourlyRatePerCore",
    "esuEstimationHours",
    "esuRetailMonthlyCost",
    "esuEstimatedMonthlyCost",
    "esuPricingEffectiveDates",
    "esuPricingMeterIds",
    "esuPricingStatus",
    "vmResourceId",
    "sqlVmResourceId",
    "sqlInstanceDiscoveryStatus",
    "sqlInstanceCount",
    "discoveredSqlEngineInstanceCount",
    "edition",
    "sqlVersion",
    "sqlConfigurations",
    "esuEligible",
    "esu2016Candidate",
    "esuEligibleEdition",
    "esuEligibleVersion",
    "esuEligibleConfigurations",
    "sqlIaasAgentVersion",
    "esuConfigured",
    "esuLastUpdatedTimestamp",
    "esuRuntimeSubscribed",
    "esuRuntimeStatus",
    "details",
    "runtimeSqlEdition",
    "runtimeSqlInstances",
    "runtimeSqlTimestamp",
    "runtimeSqlProductLevel",
    "instanceInventoryEvidence",
    "requestedHandlerVersion",
    "extensionResourceId",
    "extensionPresence",
    "extensionProvisioningState",
    "sqlObjectProvisioningState",
    "sqlObjectEnableAutomaticUpgrade",
    "extensionEnableAutomaticUpgrade",
    "extensionAutoUpgradeMinorVersion",
    "extensionReadUtc",
    "extensionErrors",
    "identityType",
    "systemAssignedIdentity",
    "arcDataRegistrationState",
    "arcDataCheckedUtc",
    "arcDataLookupError",
    "sqlManagement",
    "sqlIaasManageability",
    "sqlIaasManageabilityError",
    "sqlIaasAgentServiceStatus",
    "inventoryUploadEnabled",
    "inventoryUploadBasis",
    "inventoryUploadError",
    "inventoryMinimumVersionStatus",
    "inventoryRegionSupported",
    "latestRegionalVersion",
    "catalogCheckedUtc",
    "catalogError",
    "versionAssessment",
    "esuMinimumVersionStatus",
    "sqlRegistrationStatus",
    "inventoryReliability",
    "inventorySource",
    "inventoryConflict",
    "lastInventoryUploadTime",
    "automaticUpgradeStatus",
    "requiredAction",
    "diagnostics",
]

AZURE_VM_REPORT_FIELDS = [
    "name", "subscriptionName", "resourceGroup", "location",
    "sqlRegistrationStatus", "sqlIaasAgentVersion",
    "systemAssignedIdentity", "arcDataRegistrationState", "sqlIaasManageability",
    "discoveredSqlEngineInstanceCount", "sqlConfigurations", "inventoryReliability",
    "esu2016Candidate", "esuConfigured", "requiredAction",
    "latestRegionalVersion", "automaticUpgradeStatus", "diagnostics",
]
AZURE_VM_REPORT_HEADERS = [
    "VM name", "Subscription", "Resource group", "Region",
    "SQL registration status", "Installed SQL IaaS extension",
    "System-assigned identity", "ArcData registration", "SQL Management Service",
    "Discovered SQL Engine instances", "Detected SQL versions and editions",
    "Inventory reliability", "ESU candidate (2016)", "ESU configured", "Required action",
    "Latest extension in region", "Automatic extension upgrades", "Diagnostics JSON",
]
SQL_IAAS_ESU_MINIMUM = (2, 0, 227, 1)
SQL_IAAS_INVENTORY_MINIMUM = (2, 0, 226, 0)

AZURE_VM_SHEET = "SQL Server on Azure VMs"
AZURE_VM_SQL_SHEET = "Azure VM SQL Instances"
ARC_SERVER_SHEET = "Arc Servers"
ARC_SQL_SHEET = "Arc SQL Instances"
COST_SUMMARY_SHEET = "Summary"
PRICING_PARAMETERS_SHEET = "Pricing Parameters"
COST_CALCULATIONS_SHEET = "Cost Calculations"

SQL_SERVER_LIFECYCLE: dict[str, dict[str, date | str | None]] = {
    "2012": {"releaseDate": date(2012, 5, 20), "mainstreamEndDate": date(2017, 7, 12), "extendedEndDate": date(2022, 7, 13), "esuEndDate": date(2025, 7, 9), "source": "https://learn.microsoft.com/en-us/lifecycle/products/microsoft-sql-server-2012"},
    "2014": {"releaseDate": date(2014, 6, 5), "mainstreamEndDate": date(2019, 7, 10), "extendedEndDate": date(2024, 7, 10), "esuEndDate": date(2027, 7, 13), "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2014"},
    "2016": {"releaseDate": date(2016, 6, 1), "mainstreamEndDate": date(2021, 7, 14), "extendedEndDate": date(2026, 7, 15), "esuEndDate": date(2029, 7, 17), "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2016"},
    "2017": {"releaseDate": date(2017, 9, 29), "mainstreamEndDate": date(2022, 10, 12), "extendedEndDate": date(2027, 10, 13), "esuEndDate": None, "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2017"},
    "2019": {"releaseDate": date(2019, 11, 4), "mainstreamEndDate": date(2025, 3, 1), "extendedEndDate": date(2030, 1, 9), "esuEndDate": None, "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2019"},
    "2022": {"releaseDate": date(2022, 11, 16), "mainstreamEndDate": date(2028, 1, 12), "extendedEndDate": date(2033, 1, 12), "esuEndDate": None, "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2022"},
    "2025": {"releaseDate": date(2025, 11, 18), "mainstreamEndDate": date(2031, 1, 7), "extendedEndDate": date(2036, 1, 7), "esuEndDate": None, "source": "https://learn.microsoft.com/en-us/lifecycle/products/sql-server-2025"},
}

PRICING_PARAMETER_FIELDS = [
    "pricingKey",
    "skuName",
    "priceType",
    "currency",
    "retrievedHourlyPricePerCore",
    "marketHourlyPricePerCore",
    "discountPercent",
    "effectiveHourlyPricePerCore",
    "effectiveStartDate",
    "meterId",
    "pricingStatus",
]

COST_CALCULATION_FIELDS = [
    "deploymentType",
    "sqlVersion",
    "pricingEdition",
    "chargeTreatment",
    "pricingStatus",
    "hostId",
    "subscriptionId",
    "subscriptionName",
    "businessEntity",
    "instanceCount",
    "meteredCoreCount",
    "skuName",
    "priceType",
    "currency",
    "estimationHours",
    "retailHourlyRatePerCore",
    "effectiveHourlyRatePerCore",
    "retailMonthlyCost",
    "estimatedMonthlyCost",
    "pricingEffectiveDate",
    "pricingMeterId",
]

ESTIMATE_GAP_FIELDS = [
    "deploymentType",
    "reason",
    "hostCount",
]

COST_SUMMARY_FIELDS = [
    "deploymentType",
    "sqlVersion",
    "pricingEdition",
    "chargeTreatment",
    "pricingStatus",
    "hostCount",
    "instanceCount",
    "meteredCoreCount",
    "retailHourlyRatePerCore",
    "effectiveHourlyRatePerCore",
    "retailMonthlyCost",
    "estimatedMonthlyCost",
    "currency",
    "estimationHours",
    "pricingEffectiveDates",
    "pricingMeterIds",
]
VERSION_SUMMARY_FIELDS = [
    field for field in COST_SUMMARY_FIELDS if field != "sqlVersion"
]

AZURE_VM_INSTANCE_FIELDS = [
    "subscriptionName",
    "subscriptionId",
    "subscriptionOfferType",
    "resourceGroup",
    "vmName",
    "hostResourceId",
    "instanceResourceId",
    "instanceName",
    "serviceType",
    "sqlVersion",
    "currentVersion",
    "patchLevel",
    "edition",
    "licenseType",
    "vCoreCount",
    "instanceCoreCount",
    "lastInventoryUploadTime",
    "inventoryReliability",
    "esuEligible",
    "esuMeteredCoreCount",
    "esuConfigured",
    "details",
]

ARC_SERVER_FIELDS = [
    "subscriptionName",
    "subscriptionId",
    "subscriptionOfferType",
    "resourceGroup",
    "machineName",
    "location",
    "machineKind",
    "machineStatus",
    "arcAgentVersion",
    "osName",
    "osVersion",
    "osSku",
    "cloudProvider",
    "manufacturer",
    "model",
    "hostType",
    "physicalCoreCount",
    "logicalCoreCount",
    "esuMeteredCoreCount",
    "esuPricingCurrency",
    "esuChargeable",
    "esuChargeTreatment",
    "esuMeteredConfigurations",
    "esuRetailHourlyRatePerCore",
    "esuEffectiveHourlyRatePerCore",
    "esuEstimationHours",
    "esuRetailMonthlyCost",
    "esuEstimatedMonthlyCost",
    "esuPricingEffectiveDates",
    "esuPricingMeterIds",
    "esuPricingStatus",
    "hostResourceId",
    "sqlInstanceCount",
    "edition",
    "sqlVersion",
    "sqlConfigurations",
    "esuEligible",
    "esuEligibleEdition",
    "esuEligibleVersion",
    "esuEligibleConfigurations",
    "sqlExtensionVersion",
    "esuConfigured",
    "esuLastUpdatedTimestamp",
    "esuRuntimeSubscribed",
    "esuRuntimeStatus",
    "useEsuPhysicalCoreLicense",
    "applicableEsuLicenseCount",
    "applicableEsuLicense",
    "applicableEsuLicenseIds",
    "applicableEsuLicenseScopes",
    "applicableEsuLicenseStates",
    "details",
]

ARC_INSTANCE_FIELDS = [
    "subscriptionName",
    "subscriptionId",
    "subscriptionOfferType",
    "resourceGroup",
    "machineName",
    "hostResourceId",
    "instanceResourceId",
    "instanceName",
    "serviceType",
    "sqlVersion",
    "currentVersion",
    "patchLevel",
    "edition",
    "licenseType",
    "vCoreCount",
    "instanceCoreCount",
    "lastInventoryUploadTime",
    "esuEligible",
    "sqlExtensionVersion",
    "esuConfigured",
    "esuLastUpdatedTimestamp",
    "esuRuntimeSubscribed",
    "esuRuntimeStatus",
    "applicableEsuLicenseCount",
    "applicableEsuLicense",
    "applicableEsuLicenseIds",
    "applicableEsuLicenseScopes",
    "applicableEsuLicenseStates",
    "details",
]

AZURE_LOGGERS = (
    "azure",
    "azure.core.pipeline.policies.http_logging_policy",
    "azure.identity",
)

BUSINESS_ENTITY_METHODS = {
    "ea_department_name": "use_ea_department_name_from_billing_api",
    "management_group_hierarchy_level_0": "use_management_group_hierarchy_level_0",
    "management_group_hierarchy_level_1": "use_management_group_hierarchy_level_1",
    "management_group_hierarchy_level_2": "use_management_group_hierarchy_level_2",
    "management_group_hierarchy_level_3": "use_management_group_hierarchy_level_3",
    "management_group_hierarchy_level_4": "use_management_group_hierarchy_level_4",
    "management_group_hierarchy_level_5": "use_management_group_hierarchy_level_5",
    "management_group_hierarchy_level_6": "use_management_group_hierarchy_level_6",
}


def _vm_size_capabilities(
    records: list[dict[str, Any]], credential: TokenCredential, workers: int = 10,
) -> dict[tuple[str, str], tuple[int | None, int | None]]:
    if not records:
        return {}

    subscription_id = str(records[0].get("subscriptionId", ""))
    locations = {
        str(record.get("location", "")).lower()
        for record in records
        if record.get("location")
    }
    if not locations:
        return {}
    started = perf_counter()
    logging.info(
        "Reading VM SKU capabilities for %d region(s): %s (catalog enumeration may take several minutes)",
        len(locations), ", ".join(sorted(locations)),
    )

    def read(
        location: str,
    ) -> dict[tuple[str, str], tuple[int | None, int | None]]:
        regional_result: dict[tuple[str, str], tuple[int | None, int | None]] = {}
        for sku in list_vm_skus(
            subscription_id,
            credential,
            locations=[location],
            include_capabilities=True,
            capabilities=["vCPUs", "vCPUsAvailable"],
        ):
            capabilities = {
                name.lower(): value for name, value in sku["capabilities"].items()
            }
            vcpu_count = capabilities.get("vcpus")
            real_vcpu_count = capabilities.get("vcpusavailable", vcpu_count)
            regional_result[(sku["location"].lower(), sku["name"].lower())] = (
                vcpu_count if isinstance(vcpu_count, int) else None,
                real_vcpu_count if isinstance(real_vcpu_count, int) else None,
            )
        return regional_result

    result: dict[tuple[str, str], tuple[int | None, int | None]] = {}
    with (
        Progress(
            TextColumn("VM SKU capabilities"), BarColumn(),
            TextColumn("{task.percentage:>3.0f}%"), MofNCompleteColumn(),
            TimeElapsedColumn(), console=REPORT_CONSOLE, refresh_per_second=4,
        ) as progress,
        ThreadPoolExecutor(max_workers=workers) as executor,
    ):
        task = progress.add_task("VM SKU regions", total=len(locations))
        futures = [
            executor.submit(read, location)
            for location in sorted(locations)
        ]
        for future in as_completed(futures):
            result.update(future.result())
            progress.advance(task)
    logging.info(
        "VM SKU capabilities completed: %d regional SKU(s) in %.1fs",
        len(result), perf_counter() - started,
    )
    return result


def _esu_status(extension: Any) -> tuple[str, str, str, str, str, str, str]:
    settings = getattr(extension, "settings", None) or {}
    configured_value = settings.get("enableExtendedSecurityUpdates")
    configured = (
        "true"
        if configured_value is True
        else "false" if configured_value is False else ""
    )
    last_updated = str(settings.get("esuLastUpdatedTimestamp", "") or "")
    instance_view = getattr(extension, "instance_view", None)
    agent_version = str(
        getattr(instance_view, "type_handler_version", "")
        or ""
    )
    substatuses = getattr(instance_view, "substatuses", None) or []
    resource_provider_plugin = next(
        (
            status
            for status in substatuses
            if "/resource provider plugin/"
            in str(getattr(status, "code", "")).lower()
        ),
        None,
    )
    runtime_sql_version = ""
    if resource_provider_plugin is not None:
        try:
            runtime_sql_version = str(
                json.loads(
                    str(getattr(resource_provider_plugin, "message", "") or "")
                ).get("SqlVersion", "")
                or ""
            )
        except (json.JSONDecodeError, AttributeError) as exc:
            logging.warning("Invalid SQL resource provider plugin response: %s", exc)

    esu_plugin = next(
        (
            status
            for status in substatuses
            if "/esuplugin/" in str(getattr(status, "code", "")).lower()
        ),
        None,
    )
    if esu_plugin is None:
        return agent_version, runtime_sql_version, configured, last_updated, "", "ESU plugin status not found", ""

    message = str(getattr(esu_plugin, "message", "") or "")
    try:
        subscribed = json.loads(message).get("enableExtendedSecurityUpdates")
    except (json.JSONDecodeError, AttributeError):
        logging.warning("Invalid ESU plugin response")
        return agent_version, runtime_sql_version, configured, last_updated, "", "Invalid ESU plugin response", "Invalid ESU plugin JSON"

    if subscribed is True:
        return agent_version, runtime_sql_version, configured, last_updated, "true", "Extension-reported ESU enabled", ""
    if subscribed is False:
        return agent_version, runtime_sql_version, configured, last_updated, "false", "Extension-reported ESU disabled", ""
    return agent_version, runtime_sql_version, configured, last_updated, "", "Extension-reported ESU flag unavailable", ""


def _arc_extension_status(extension: dict[str, Any]) -> dict[str, str]:
    settings = extension.get("settings", {}) or {}
    configured_value = settings.get("enableExtendedSecurityUpdates")
    configured = (
        "true" if configured_value is True else "false" if configured_value is False else ""
    )
    physical_core_license = settings.get("UseEsuPhysicalCoreLicense")
    if physical_core_license is None:
        physical_core_license = settings.get("UsePhysicalEsuCoreLicense")
    if isinstance(physical_core_license, dict):
        physical_core_license = physical_core_license.get("IsApplied")
    use_physical_core_license = (
        "true"
        if physical_core_license is True
        else "false" if physical_core_license is False else ""
    )
    message = str(extension.get("statusMessage", "") or "")
    match = re.search(
        r"EsuPlugin:\s*(\{[^}]*\})",
        message,
        flags=re.IGNORECASE,
    )
    runtime_subscribed = ""
    runtime_status = "ESU plugin status not found"
    if match:
        try:
            runtime_value = json.loads(match.group(1)).get(
                "enableExtendedSecurityUpdates"
            )
            if runtime_value is True:
                runtime_subscribed = "true"
                runtime_status = "Extension-reported ESU enabled"
            elif runtime_value is False:
                runtime_subscribed = "false"
                runtime_status = "Extension-reported ESU disabled"
        except json.JSONDecodeError:
            runtime_status = "Invalid ESU plugin response"

    return {
        "sqlExtensionVersion": str(extension.get("typeHandlerVersion", "") or ""),
        "esuConfigured": configured,
        "esuLastUpdatedTimestamp": str(
            settings.get("esuLastUpdatedTimestamp", "") or ""
        ),
        "esuRuntimeSubscribed": runtime_subscribed,
        "esuRuntimeStatus": runtime_status,
        "useEsuPhysicalCoreLicense": use_physical_core_license,
        "details": "",
    }


def _applicable_esu_licenses(
    record: dict[str, Any],
    licenses: list[dict[str, Any]],
    eligible_versions: set[str],
) -> list[dict[str, Any]]:
    subscription_id = str(record.get("subscriptionId", "")).lower()
    resource_group = str(record.get("resourceGroup", "")).lower()
    applicable = []
    for license_record in licenses:
        license_year_match = re.search(
            r"\b\d{4}\b", str(license_record.get("version", ""))
        )
        license_year = license_year_match.group() if license_year_match else ""
        if license_year not in eligible_versions:
            continue
        scope_type = str(license_record.get("scopeType", "")).lower()
        same_subscription = (
            str(license_record.get("subscriptionId", "")).lower() == subscription_id
        )
        same_resource_group = (
            str(license_record.get("resourceGroup", "")).lower() == resource_group
        )
        if (
            scope_type == "tenant"
            or (scope_type == "subscription" and same_subscription)
            or (scope_type == "resourcegroup" and same_subscription and same_resource_group)
        ):
            applicable.append(license_record)
    return applicable


def _add_arc_license_status(
    record: dict[str, Any],
    licenses: list[dict[str, Any]],
    eligible_versions: set[str],
) -> None:
    applicable = _applicable_esu_licenses(record, licenses, eligible_versions)
    active = sorted(
        (
            license_record
            for license_record in applicable
            if str(license_record.get("activationState", "")).lower()
            in {"active", "activated", "enabled"}
        ),
        key=lambda item: str(item.get("id", "")).lower(),
    )
    license_names = [
        str(item.get("name") or item.get("id") or "") for item in active
    ]
    record.update(
        applicableEsuLicenseCount=len(active),
        applicableEsuLicense=(
            license_names[0]
            if len(license_names) == 1
            else "Multiple" if license_names else ""
        ),
        applicableEsuLicenseIds="; ".join(str(item.get("id", "")) for item in active),
        applicableEsuLicenseScopes="; ".join(
            str(item.get("scopeType", "")) for item in active
        ),
        applicableEsuLicenseStates="; ".join(
            str(item.get("activationState", "")) for item in active
        ),
    )


def _extract_sql_year(value: Any) -> str:
    match = re.search(r"(?<!\d)(20\d{2})(?!\d)", str(value or ""))
    return match.group() if match else ""


def _sql_year(record: dict[str, Any]) -> str:
    return _extract_sql_year(record.get("sqlVersion", ""))


def _subscription_offer_type(record: dict[str, Any]) -> str:
    quota_id = str(record.get("subscriptionQuotaId", "") or "")
    normalized = quota_id.lower()
    if "devtest" in normalized:
        return "Dev/Test"
    if normalized.startswith("enterpriseagreement_"):
        return "Enterprise"
    if normalized.startswith("msdn_"):
        return "Visual Studio"
    if normalized.startswith("freetrial_"):
        return "Free Trial"
    if normalized.startswith("payasyougo_"):
        return "Pay-As-You-Go"
    return quota_id or "Unknown"


def _esu_eligibility(
    record: dict[str, Any], versions: tuple[str, ...] = ("2014", "2016"),
) -> bool | None:
    year = _sql_year(record)
    edition = str(record.get("edition") or "").lower()
    if edition == "unknown":
        edition = ""
    if edition and edition not in {"standard", "enterprise"}:
        return False
    if year and year not in versions:
        return False
    if not year or not edition:
        return None
    return True


def _eligibility_summary(states: list[bool | None], conflict: bool = False) -> str:
    if conflict:
        return "unknown"
    if True in states:
        return "true"
    return "unknown" if not states or None in states else "false"


def _is_esu_eligible(record: dict[str, Any]) -> bool:
    return _esu_eligibility(record) is True


def _bool_text(value: Any) -> str:
    return "true" if value is True else "false" if value is False else ""


def _version_tuple(value: Any) -> tuple[int, ...] | None:
    text = str(value or "")
    if not re.fullmatch(r"\d+\.\d+\.\d+\.\d+", text):
        return None
    return tuple(int(part) for part in text.split("."))


def _inventory_time(value: Any) -> datetime | None:
    text = str(value or "")
    if not text:
        return None
    epoch = re.fullmatch(r"/Date\((-?\d+)\)/", text)
    try:
        if epoch:
            milliseconds = int(epoch.group(1))
            if milliseconds == -62135596800000:
                logging.debug("SQL inventory timestamp not set (.NET DateTime.MinValue)")
                return None
            return datetime(1970, 1, 1, tzinfo=timezone.utc) + timedelta(milliseconds=milliseconds)
        result = datetime.fromisoformat(text.replace("Z", "+00:00"))
        return result.replace(tzinfo=timezone.utc) if result.tzinfo is None else result
    except (ValueError, OverflowError, OSError):
        logging.warning("Invalid SQL inventory timestamp: %s", text)
        return None


def _merge_sql_vm_hosts(
    registrations: list[dict[str, Any]], extensions: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    hosts: dict[str, dict[str, Any]] = {}
    for item in [*registrations, *extensions]:
        host_id = str(item.get("vmResourceId", "")).lower()
        if not host_id:
            raise ValueError("SQL inventory record has no Compute VM resource ID")
        host = hosts.setdefault(host_id, {})
        host.update({key: value for key, value in item.items() if value not in (None, "")})
        host["vmResourceId"] = host_id
        parts = host_id.split("/")
        host["resourceGroup"] = parts[4]
        host["vmName"] = host.get("vmName") or parts[-1]
        host["name"] = host["vmName"]
    return [hosts[key] for key in sorted(hosts)]


def _regional_extension_catalogs(
    records: list[dict[str, Any]], credential: TokenCredential, workers: int = 10,
) -> dict[str, dict[str, str]]:
    by_region = {
        str(record["location"]).lower(): str(record["subscriptionId"])
        for record in records if record.get("location")
    }
    started = perf_counter()
    logging.info("Reading SQL IaaS extension catalogs for %d region(s)", len(by_region))

    def read(entry: tuple[str, str]) -> tuple[str, dict[str, str]]:
        region, subscription = entry
        observation = {
            "latestRegionalVersion": "",
            "catalogCheckedUtc": datetime.now(timezone.utc).isoformat(),
            "catalogError": "",
        }
        try:
            with ComputeManagementClient(credential, subscription) as client:
                versions = [
                    str(image.name or "")
                    for image in client.virtual_machine_extension_images.list_versions(
                        region, "Microsoft.SqlServer.Management", "SqlIaaSAgent"
                    )
                    if _version_tuple(image.name) is not None
                ]
            if not versions:
                observation["catalogError"] = "No four-part extension versions returned"
                logging.warning("SQL IaaS catalog unavailable for %s: no versions", region)
            else:
                observation["latestRegionalVersion"] = max(
                    versions, key=lambda value: _version_tuple(value) or ()
                )
        except HttpResponseError as exc:
            observation["catalogError"] = str(exc)
            logging.warning("SQL IaaS catalog read failed for %s: %s", region, exc)
        return region, observation

    result: dict[str, dict[str, str]] = {}
    with (
        Progress(
            TextColumn("SQL IaaS regional catalogs"), BarColumn(),
            TextColumn("{task.percentage:>3.0f}%"), MofNCompleteColumn(),
            TimeElapsedColumn(), console=REPORT_CONSOLE, refresh_per_second=4,
        ) as progress,
        ThreadPoolExecutor(max_workers=workers) as executor,
    ):
        task = progress.add_task("SQL IaaS catalog regions", total=len(by_region))
        futures = [
            executor.submit(read, entry)
            for entry in sorted(by_region.items())
        ]
        for future in as_completed(futures):
            region, observation = future.result()
            result[region] = observation
            progress.advance(task)
    logging.info(
        "SQL IaaS extension catalogs completed: %d region(s), %d unavailable, in %.1fs",
        len(result), sum(bool(item["catalogError"]) for item in result.values()),
        perf_counter() - started,
    )
    return result


def _arcdata_provider_states(
    records: list[dict[str, Any]], credential: TokenCredential, workers: int = 10,
) -> dict[str, dict[str, str]]:
    subscriptions = sorted({str(record["subscriptionId"]).lower() for record in records})
    if not subscriptions:
        return {}
    started = perf_counter()
    logging.info("Checking Microsoft.AzureArcData registration in %d subscription(s)", len(subscriptions))

    def read(subscription: str) -> tuple[str, dict[str, str]]:
        observation = {
            "arcDataRegistrationState": "",
            "arcDataCheckedUtc": datetime.now(timezone.utc).isoformat(),
            "arcDataLookupError": "",
        }
        request = urllib.request.Request(
            f"https://management.azure.com/subscriptions/{subscription}"
            "/providers/Microsoft.AzureArcData?api-version=2021-04-01",
            headers={"Authorization": f"Bearer {credential.get_token('https://management.azure.com/.default').token}"},
        )
        try:
            with urllib.request.urlopen(request, timeout=30) as response:
                payload = json.load(response)
            state = payload.get("registrationState") if isinstance(payload, dict) else None
            if not isinstance(state, str) or not state.strip():
                raise ValueError("Provider response has no valid registrationState")
            observation["arcDataRegistrationState"] = state
        except (urllib.error.URLError, ValueError, TypeError) as exc:
            observation["arcDataLookupError"] = str(exc)
            logging.warning("Microsoft.AzureArcData registration read failed for %s: %s", subscription, exc)
        return subscription, observation

    with ThreadPoolExecutor(max_workers=workers) as executor:
        observations = dict(executor.map(read, subscriptions))
    logging.info(
        "Microsoft.AzureArcData registration checks completed: %d subscription(s), %d failed, in %.1fs",
        len(observations),
        sum(bool(item["arcDataLookupError"]) for item in observations.values()),
        perf_counter() - started,
    )
    return observations


def _azure_vm_assessments(record: dict[str, Any]) -> None:
    presence = record.get("extensionPresence", "unknown")
    registered = bool(record.get("sqlVmResourceId"))
    record["sqlRegistrationStatus"] = (
        "Unknown - extension lookup incomplete" if presence == "unknown"
        else "Registered + extension present" if registered and presence == "present"
        else "Extension only - SQL object missing in scope" if presence == "present"
        else "SQL object only - extension missing in scope" if registered
        else "Neither resource found in scope"
    )
    sql_auto = record.get("sqlObjectEnableAutomaticUpgrade", "")
    ext_auto = record.get("extensionEnableAutomaticUpgrade", "")
    record["automaticUpgradeStatus"] = (
        "Unknown/incomplete" if not sql_auto or not ext_auto
        else "Conflicting" if sql_auto != ext_auto
        else "Enabled" if ext_auto == "true" else "Disabled"
    )
    installed = _version_tuple(record.get("sqlIaasAgentVersion"))
    latest = _version_tuple(record.get("latestRegionalVersion"))
    record["esuMinimumVersionStatus"] = (
        "Unknown" if installed is None
        else "Meets minimum" if installed >= SQL_IAAS_ESU_MINIMUM
        else "Below minimum"
    )
    record["versionAssessment"] = (
        "Unknown" if installed is None or latest is None
        else "Matches regional catalog" if installed == latest
        else "Behind regional catalog" if installed < latest
        else "Newer than regional catalog"
    )
    identity = record.get("systemAssignedIdentity")
    if isinstance(identity, bool):
        record["systemAssignedIdentity"] = _bool_text(identity)
    record["inventoryMinimumVersionStatus"] = (
        "Unknown" if installed is None
        else "Meets minimum" if installed >= SQL_IAAS_INVENTORY_MINIMUM
        else "Below minimum"
    )
    record["inventoryRegionSupported"] = ""
    actions: list[str] = []
    if not registered:
        actions.append("Validate/register the missing SQL VM object")
    if presence == "missing":
        actions.append("Register/restore the SQL IaaS extension")
    elif presence == "unknown":
        actions.append("Resolve the extension lookup error")
    for key, label in (
        ("sqlObjectProvisioningState", "SQL VM object"),
        ("extensionProvisioningState", "SQL IaaS extension"),
    ):
        state = str(record.get(key, "")).lower()
        if state and state != "succeeded":
            actions.append(f"Investigate {label} provisioning: {record[key]}")
    if record.get("esu2016Candidate") == "unknown":
        actions.append("Validate SQL version/edition and inventory completeness")
    if record.get("inventoryConflict") == "true":
        actions.append("Reconcile conflicting SQL inventory evidence")
    if record.get("systemAssignedIdentity") == "false":
        actions.append("Unified inventory: enable a system-assigned managed identity")
    elif record.get("systemAssignedIdentity") != "true":
        actions.append("Unified inventory: verify system-assigned managed identity")
    provider_state = str(record.get("arcDataRegistrationState") or "").lower()
    if record.get("arcDataLookupError"):
        actions.append("Unified inventory: resolve Microsoft.AzureArcData registration lookup")
    elif provider_state == "registering":
        actions.append("Unified inventory: wait for Microsoft.AzureArcData registration to complete")
    elif provider_state in {"notregistered", "unregistered", "unregistering"}:
        actions.append("Unified inventory: register Microsoft.AzureArcData")
    elif provider_state != "registered":
        actions.append("Unified inventory: verify Microsoft.AzureArcData registration")
    if record.get("sqlIaasManageabilityError"):
        actions.append("SQL manageability: resolve extension SqlManagement flag evidence")
    elif record.get("sqlIaasManageability") == "false":
        actions.append("SQL manageability: enable SQL IaaS services")
    elif record.get("sqlIaasManageability") != "true":
        actions.append("SQL manageability: verify extension SqlManagement.IsEnabled")
    if record.get("esu2016Candidate") != "true" and (
        installed is None or installed < SQL_IAAS_INVENTORY_MINIMUM
    ):
        actions.append("Unified inventory: verify/upgrade extension to at least 2.0.226.0")
    if record.get("inventoryUploadEnabled") == "false":
        actions.append("Unified inventory: enable InventoryUploadOnAzureVM")
    if record.get("inventoryUploadError"):
        actions.append("Unified inventory: resolve inventory feature-flag evidence")
    if record.get("esu2016Candidate") == "true":
        if installed is None:
            actions.append("Verify installed extension meets ESU minimum 2.0.227.1")
        elif installed < SQL_IAAS_ESU_MINIMUM:
            actions.append("Upgrade SQL IaaS extension to at least 2.0.227.1")
        if record.get("esuConfigured") == "false":
            actions.append("Subscribe to ESU after validating prerequisites/licensing")
        elif record.get("esuConfigured") != "true":
            actions.append("Verify explicit ESU configuration")
    if (
        record.get("esuConfigured") in {"true", "false"}
        and record.get("esuRuntimeSubscribed") in {"true", "false"}
        and record["esuConfigured"] != record["esuRuntimeSubscribed"]
    ):
        actions.append("Investigate ESU setting versus extension-reported flag mismatch")
    if record.get("catalogError"):
        actions.append("Resolve regional extension catalog lookup")
    record["requiredAction"] = "; ".join(actions) or "No issue identified in collected checks"


def _summarize_azure_vm(
    vm: dict[str, Any],
    instances: list[dict[str, Any]],
    extension_status: dict[str, str],
) -> dict[str, str]:
    record = dict(vm)
    record["subscriptionOfferType"] = _subscription_offer_type(record)
    record.update(extension_status)
    record["registeredImageVersion"] = record.get("version", "")
    record["registeredImageEdition"] = record.get("edition", "")
    sql_auto = record.get("sqlObjectEnableAutomaticUpgrade")
    if isinstance(sql_auto, bool):
        record["sqlObjectEnableAutomaticUpgrade"] = _bool_text(sql_auto)
    record["availableVcpuCount"] = record.get(
        "availableVcpuCount", record.get("realVcpuCount", "")
    )

    runtime_instances = json.loads(record.get("runtimeSqlInstances", "") or "[]")
    if not runtime_instances and record.get("runtimeSqlVersion"):
        runtime_instances = [{
            "instanceName": record.get("runtimeSqlInstanceName", ""),
            "sqlVersion": record["runtimeSqlVersion"],
            "edition": record.get("runtimeSqlEdition", ""),
        }]
    upload_times = [
        parsed for item in instances
        if (parsed := _inventory_time(item.get("lastInventoryUploadTime"))) is not None
    ]
    latest_upload = max(upload_times) if upload_times else None
    runtime_time = _inventory_time(record.get("runtimeSqlTimestamp"))
    conflict = False
    for runtime in runtime_instances:
        comparable = [
            item for item in instances
            if str(item.get("instanceName", "")).lower()
            == str(runtime.get("instanceName", "")).lower()
        ]
        if not comparable and len(runtime_instances) == 1:
            comparable = instances
        runtime_year = _sql_year(runtime)
        runtime_edition = str(runtime.get("edition", "")).lower()
        if comparable and not any(
            (not runtime_year or not _sql_year(item) or _sql_year(item) == runtime_year)
            and (
                not runtime_edition or not item.get("edition")
                or str(item["edition"]).lower() == runtime_edition
            )
            for item in comparable
        ):
            conflict = True
    use_runtime = bool(runtime_instances) and (
        not instances or (
            conflict and runtime_time is not None and latest_upload is not None
            and runtime_time > latest_upload
        )
    )
    assessed_instances = runtime_instances if use_runtime else instances
    record["inventorySource"] = (
        "SQL IaaS extension" if use_runtime else "Instance inventory" if instances else "Unavailable"
    )
    record["sqlInstanceDiscoveryStatus"] = (
        "Available" if instances else "Extension metadata only" if runtime_instances else "No instances discovered"
    )
    record["sqlInstanceCount"] = len(assessed_instances) if assessed_instances else ""
    record["discoveredSqlEngineInstanceCount"] = str(sum(
        str(item.get("serviceType", "")).lower() == "engine" for item in instances
    ))
    record["lastInventoryUploadTime"] = latest_upload.isoformat() if latest_upload else ""
    record["inventoryConflict"] = _bool_text(conflict)
    record["instanceInventoryEvidence"] = json.dumps([
        {key: item.get(key) for key in (
            "instanceName", "serviceType", "sqlVersion", "edition",
            "lastInventoryUploadTime", "currentVersion", "patchLevel",
        )}
        for item in instances
    ], default=str)
    record["inventoryReliability"] = (
        "Conflicting sources; older instance inventory" if conflict and use_runtime
        else "Conflicting sources" if conflict
        else "Instance inventory; completeness unverified" if instances
        else "Reported instances only; completeness unverified" if len(runtime_instances) > 1
        else "Primary-instance metadata only" if runtime_instances
        else "Unavailable"
    )
    if instances:
        age = (
            max(0, int((datetime.now(timezone.utc) - min(upload_times)).total_seconds() / 3600))
            if upload_times else None
        )
        record["inventoryReliability"] += (
            f"; oldest upload {age}h ago" if age is not None else "; upload time unknown"
        )
    eligibility_assessments = assessed_instances or [{}]
    eligibility_states = [_esu_eligibility(item) for item in eligibility_assessments]
    eligible_instances = [item for item in assessed_instances if _is_esu_eligible(item)]
    record.update(
        edition=_summary([str(item.get("edition", "")) for item in assessed_instances]),
        sqlVersion=_summary(
            [
                _sql_year(item)
                or ("Unknown" if str(item.get("sqlVersion", "")).strip() else "")
                for item in assessed_instances
            ]
        ),
        sqlConfigurations="; ".join(
            sorted(
                {
                    _sql_configuration(item)
                    for item in assessed_instances
                    if _sql_configuration(item)
                },
                key=str.lower,
            )
        ),
        esuEligible=_eligibility_summary(eligibility_states, conflict),
        esu2016Candidate=_eligibility_summary(
            [_esu_eligibility(item, ("2016",)) for item in eligibility_assessments],
            conflict,
        ),
        esuEligibleEdition=_summary(
            [str(item.get("edition", "")) for item in eligible_instances]
        ),
        esuEligibleVersion=_summary([_sql_year(item) for item in eligible_instances]),
        esuEligibleConfigurations="; ".join(
            sorted(
                {
                    _sql_configuration(item)
                    for item in eligible_instances
                    if _sql_configuration(item)
                },
                key=str.lower,
            )
        ),
        esuMeteredCoreCount=(
            max(4, int(record["availableVcpuCount"]))
            if eligible_instances
            and str(record.get("availableVcpuCount", "")).isdigit()
            else ""
        ),
    )
    if conflict:
        record.update(
            esuEligibleConfigurations="", esuEligibleEdition="", esuEligibleVersion="",
            esuMeteredCoreCount="",
        )
    _azure_vm_assessments(record)
    return {field: str(record.get(field, "") or "") for field in CSV_FIELDS}


def _azure_vm_instance_row(
    instance: dict[str, Any], vm_row: dict[str, str]
) -> dict[str, str]:
    record = dict(instance)
    record["subscriptionOfferType"] = _subscription_offer_type(record)
    record["vmName"] = vm_row.get("name", "")
    eligibility = _esu_eligibility(record)
    if vm_row.get("inventoryConflict") == "true":
        eligibility = None
    eligible = eligibility is True
    record["esuEligible"] = "true" if eligible else "unknown" if eligibility is None else "false"
    for field in (
        "esuConfigured",
        "inventoryReliability",
        "details",
    ):
        record[field] = vm_row.get(field, "")
    record["esuMeteredCoreCount"] = (
        vm_row.get("esuMeteredCoreCount", "") if eligible else ""
    )
    return {
        field: str(record.get(field, "") or "")
        for field in AZURE_VM_INSTANCE_FIELDS
    }


def _summary(values: list[str]) -> str:
    unique = sorted({value for value in values if value}, key=str.lower)
    return unique[0] if len(unique) == 1 else "Mixed" if unique else ""


def _sql_configuration(record: dict[str, Any]) -> str:
    edition = str(record.get("edition", "") or "")
    version = _sql_year(record) or str(record.get("sqlVersion", "") or "")
    return " ".join(part for part in (edition, version) if part)


def _arc_host_type(server: dict[str, Any]) -> str:
    identity = " ".join(
        str(server.get(field, "") or "").lower()
        for field in ("manufacturer", "model", "cloudProvider", "machineKind")
    )
    virtual_markers = (
        "virtual",
        "vmware",
        "qemu",
        "amazon ec2",
        "openstack",
        "google compute engine",
        "nutanix",
        "kvm",
        "xen",
        "hyper-v",
        "parallels",
        "bochs",
        "bhyve",
        "ovirt",
        "droplet",
        "azshci",
    )
    return "Virtual" if any(marker in identity for marker in virtual_markers) else "Physical"


def _esu_billable_core_count(server: dict[str, Any]) -> int | None:
    host_type = _arc_host_type(server)
    field = "logicalCoreCount" if host_type == "Virtual" else "physicalCoreCount"
    try:
        core_count = int(server.get(field, 0) or 0)
    except (TypeError, ValueError):
        return None
    return max(4, core_count) if core_count else None


def _summarize_arc_server(
    server: dict[str, Any],
    instances: list[dict[str, Any]],
    extension_status: dict[str, str],
    licenses: list[dict[str, Any]],
) -> dict[str, str]:
    eligibility_states = [_esu_eligibility(record) for record in instances]
    eligible_instances = [record for record in instances if _is_esu_eligible(record)]
    eligible_versions = {_sql_year(record) for record in eligible_instances}
    record = dict(server)
    record["subscriptionOfferType"] = _subscription_offer_type(record)
    record.update(extension_status)
    record.update(
        hostType=_arc_host_type(server),
        esuMeteredCoreCount=(
            _esu_billable_core_count(server) if eligible_instances else ""
        ),
        sqlInstanceCount=len(instances),
        edition=_summary([str(item.get("edition", "")) for item in instances]),
        sqlVersion=_summary([_sql_year(item) for item in instances]),
        sqlConfigurations="; ".join(
            sorted(
                {
                    _sql_configuration(item)
                    for item in instances
                    if _sql_configuration(item)
                },
                key=str.lower,
            )
        ),
        esuEligible=(
            "true"
            if eligible_instances
            else "unknown" if None in eligibility_states else "false"
        ),
        esuEligibleEdition=_summary(
            [str(item.get("edition", "")) for item in eligible_instances]
        ),
        esuEligibleVersion=_summary([_sql_year(item) for item in eligible_instances]),
        esuEligibleConfigurations="; ".join(
            sorted(
                {
                    _sql_configuration(item)
                    for item in eligible_instances
                    if _sql_configuration(item)
                },
                key=str.lower,
            )
        ),
    )
    _add_arc_license_status(record, licenses, eligible_versions)
    return {field: str(record.get(field, "") or "") for field in ARC_SERVER_FIELDS}


def _arc_instance_row(
    instance: dict[str, Any],
    server: dict[str, Any] | None,
    extension_status: dict[str, str],
    licenses: list[dict[str, Any]],
) -> dict[str, str]:
    record = dict(instance)
    record["subscriptionOfferType"] = _subscription_offer_type(record)
    if server:
        record["machineName"] = server.get("machineName", "")
        record["resourceGroup"] = server.get("resourceGroup", "")
    record.update(extension_status)
    eligibility = _esu_eligibility(record)
    eligible = eligibility is True
    record["esuEligible"] = (
        "true" if eligible else "unknown" if eligibility is None else "false"
    )
    _add_arc_license_status(
        record, licenses, {_sql_year(record)} if eligible else set()
    )
    return {
        field: str(record.get(field, "") or "") for field in ARC_INSTANCE_FIELDS
    }


def _extension_evidence(extension: Any) -> dict[str, str]:
    (
        agent_version, runtime_sql_version, configured, last_updated,
        reported_flag, status, details,
    ) = _esu_status(extension)
    evidence = {
        "sqlIaasAgentVersion": agent_version,
        "requestedHandlerVersion": str(getattr(extension, "type_handler_version", "") or ""),
        "runtimeSqlVersion": runtime_sql_version,
        "esuConfigured": configured,
        "esuLastUpdatedTimestamp": last_updated,
        "esuRuntimeSubscribed": reported_flag,
        "esuRuntimeStatus": status,
        "details": details,
        "extensionPresence": "present",
        "extensionProvisioningState": str(getattr(extension, "provisioning_state", "") or ""),
        "extensionEnableAutomaticUpgrade": _bool_text(getattr(extension, "enable_automatic_upgrade", None)),
        "extensionAutoUpgradeMinorVersion": _bool_text(getattr(extension, "auto_upgrade_minor_version", None)),
        "extensionReadUtc": datetime.now(timezone.utc).isoformat(),
    }
    view = getattr(extension, "instance_view", None)
    substatuses = getattr(view, "substatuses", None) or []
    errors = [
        {"code": item.code, "message": item.message}
        for item in substatuses
        if str(getattr(item.level, "value", item.level) or "").lower() == "error"
    ]
    agent = next(
        (item for item in substatuses if "/sql server iaas agent/" in str(item.code).lower()),
        None,
    )
    evidence["sqlIaasAgentServiceStatus"] = str(agent.code) if agent is not None else ""
    settings = getattr(extension, "settings", None) or {}
    if "SqlManagement" in settings:
        management = settings["SqlManagement"]
        if isinstance(management, dict) and isinstance(management.get("IsEnabled"), bool):
            evidence["sqlIaasManageability"] = _bool_text(management["IsEnabled"])
        else:
            message = "SqlManagement.IsEnabled is not a Boolean setting"
            logging.warning("Cannot assess SQL manageability: %s", message)
            evidence["sqlIaasManageabilityError"] = message
            errors.append({"code": "SQL manageability flag error", "message": message})
    try:
        flags = settings.get("FeatureFlags", [])
        if not isinstance(flags, list) or any(not isinstance(flag, dict) for flag in flags):
            raise ValueError("FeatureFlags is not a list of objects")
        overrides = [
            flag for flag in flags
            if str(flag.get("Name", "")).lower() == "inventoryuploadonazurevm"
        ]
        if len(overrides) > 1 or (overrides and not isinstance(overrides[0].get("Enable"), bool)):
            raise ValueError("Invalid or duplicate InventoryUploadOnAzureVM override")
        installed = _version_tuple(agent_version)
        enabled = (
            overrides[0]["Enable"] if overrides
            else True if installed is not None and installed >= SQL_IAAS_INVENTORY_MINIMUM
            else None
        )
        evidence["inventoryUploadEnabled"] = _bool_text(enabled)
        evidence["inventoryUploadBasis"] = (
            "Explicit FeatureFlags override" if overrides
            else "Documented default enabled (2.0.226.0+)" if enabled is True
            else "Default unavailable for this installed version"
        )
    except (ValueError, TypeError) as exc:
        logging.warning("Cannot assess SQL inventory feature flag: %s", exc)
        evidence["inventoryUploadError"] = str(exc)
        errors.append({"code": "Inventory feature flag error", "message": str(exc)})
    provider = next(
        (item for item in substatuses if "/resource provider plugin/" in str(item.code).lower()),
        None,
    )
    if provider is not None:
        try:
            payload = json.loads(str(provider.message or ""))
            if not isinstance(payload, dict):
                raise ValueError("Resource provider plugin response is not an object")
            for key in ("InstalledSqlSkusAndInstances", "SqlInstancesInfo"):
                items = payload.get(key) or []
                if not isinstance(items, list) or any(not isinstance(item, dict) for item in items):
                    raise ValueError(f"Invalid {key} in SQL resource provider metadata")
            skus = {
                str(item.get("Instance", "")).lower(): str(item.get("Sku", ""))
                for item in payload.get("InstalledSqlSkusAndInstances", []) or []
                if isinstance(item, dict)
            }
            runtime = [
                {
                    "instanceName": str(item.get("InstanceName", "")),
                    "sqlVersion": str(item.get("Version", "")),
                    "edition": skus.get(str(item.get("InstanceName", "")).lower(), ""),
                }
                for item in payload.get("SqlInstancesInfo", []) or []
                if isinstance(item, dict)
            ]
            target = str(payload.get("TargetSqlInstance", ""))
            if not runtime and payload.get("SqlVersion"):
                runtime = [{
                    "instanceName": target,
                    "sqlVersion": str(payload["SqlVersion"]),
                    "edition": str(payload.get("SqlSku", "")),
                }]
            for item in runtime:
                if item["instanceName"].lower() == target.lower() and not item["edition"]:
                    item["edition"] = str(payload.get("SqlSku", ""))
            metadata_time = _inventory_time(payload.get("LastUpdatedTimeUtc"))
            evidence.update(
                runtimeSqlEdition=str(payload.get("SqlSku", "")),
                runtimeSqlInstances=json.dumps(runtime),
                runtimeSqlTimestamp=metadata_time.isoformat() if metadata_time else "",
                runtimeSqlProductLevel=str(payload.get("SqlProductLevel", "")),
            )
        except (ValueError, TypeError) as exc:
            logging.warning("Cannot parse SQL instance metadata: %s", exc)
            errors.append({"code": "SQL metadata parse error", "message": str(exc)})
            evidence["details"] = "SQL instance metadata could not be parsed"
    evidence["extensionErrors"] = json.dumps(errors)
    return evidence


def _enrich_vm(
    record: dict[str, Any],
    credential: TokenCredential,
    instances: list[dict[str, Any]],
) -> dict[str, str]:
    extension_status = {
        "extensionPresence": "unknown",
        "extensionReadUtc": datetime.now(timezone.utc).isoformat(),
    }
    client = ComputeManagementClient(credential, str(record["subscriptionId"]))
    try:
        extension = client.virtual_machine_extensions.get(
            str(record["resourceGroup"]),
            str(record.get("vmName", "")),
            str(record.get("extensionName") or "SqlIaasExtension"),
            expand="instanceView",
        )
        properties = getattr(extension, "properties", None)
        extension_type = (
            getattr(properties, "type", None)
            or getattr(extension, "virtual_machine_extension_type", None)
        )
        if (
            str(getattr(extension, "publisher", "")).lower() != "microsoft.sqlserver.management"
            or str(extension_type or "").lower() != "sqliaasagent"
        ):
            extension_status.update(
                extensionPresence="missing",
                details="Extension at the expected name is not the SQL IaaS publisher/type",
            )
            logging.warning("Non-SQL extension at expected name on %s", record.get("vmName"))
        else:
            extension_status.update(_extension_evidence(extension))
        extension_status["extensionResourceId"] = str(
            getattr(extension, "id", "") or record.get("extensionResourceId", "")
        )
    except HttpResponseError as exc:
        if exc.status_code == 404:
            extension_status["extensionPresence"] = "missing"
            extension_status["esuRuntimeStatus"] = "SQL IaaS Agent not found"
        else:
            extension_status["esuRuntimeStatus"] = "Status unavailable"
        extension_status["details"] = str(exc)
        logging.warning("SQL IaaS extension read failed for %s: %s", record.get("vmName"), exc)
    finally:
        client.close()

    return _summarize_azure_vm(record, instances, extension_status)


def _parse_subscription_ids(value: str) -> list[str]:
    """Parse a comma-separated subscription ID list, preserving input order."""
    subscription_ids = list(
        dict.fromkeys(
            item.strip()
            for item in value.split(",")
            if item.strip()
        )
    )
    if not subscription_ids:
        raise argparse.ArgumentTypeError(
            "--subscriptions requires at least one subscription ID"
        )
    return subscription_ids


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--subscriptions",
        dest="subscription_ids",
        type=_parse_subscription_ids,
        metavar="ID[,ID...]",
        help=(
            "Comma-separated subscription IDs to inspect. "
            "Omit to inspect every accessible subscription."
        ),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("sql_esu_status.xlsx"),
        help="Output Excel path (default: sql_esu_status.xlsx).",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=10,
        help="Maximum parallel instance-view requests (default: 10).",
    )
    parser.add_argument(
        "--pricing-currency",
        type=_parse_pricing_currency,
        default="USD",
        metavar="CODE",
        help="Currency for ESU pricing, for example USD or EUR (default: USD).",
    )
    parser.add_argument(
        "--business-entity-method",
        choices=tuple(BUSINESS_ENTITY_METHODS),
        help=(
            "Optionally add businessEntity to inventory sheets. "
            "Use ea_department_name for the current EA department, or "
            "management_group_hierarchy_level_0 through "
            "management_group_hierarchy_level_6 for the selected management "
            "group level. Level 0 is the tenant root, level 1 is the top-most "
            "management group below the tenant root, and higher levels move "
            "toward the subscription. Subscriptions without the selected "
            "level are reported as Unknown."
        ),
    )
    add_auth_arguments(parser.add_argument_group("Authentication"))
    inventory = parser.add_mutually_exclusive_group()
    inventory.add_argument(
        "--only-sql-server-on-azure-virtual-machines",
        action="store_true",
        help="Include only SQL Server on Azure Virtual Machines.",
    )
    inventory.add_argument(
        "--only-sql-server-enabled-by-azure-arc",
        action="store_true",
        help="Include only SQL Server enabled by Azure Arc.",
    )
    return parser.parse_args()


def _add_business_entity_to_rows(
    rows: list[dict[str, str]], mapping: dict[str, str]
) -> None:
    for row in rows:
        subscription_id = str(row.get("subscriptionId", "")).lower()
        row["businessEntity"] = mapping.get(subscription_id, "Unknown")


def _inventory_fields(
    fields: list[str], include_business_entity: bool
) -> list[str]:
    selected = list(fields)
    if include_business_entity:
        if "subscriptionId" in selected:
            selected.insert(selected.index("subscriptionId"), "businessEntity")
        elif "subscriptionName" in selected:
            selected.insert(selected.index("subscriptionName") + 1, "businessEntity")
    return selected


def _diagnostics_json(row: dict[str, str]) -> str:
    def boolean(key: str) -> bool | None:
        return True if row.get(key) == "true" else False if row.get(key) == "false" else None

    payload = {
        "registration": {
            "vmResourceId": row.get("vmResourceId") or None,
            "subscriptionId": row.get("subscriptionId") or None,
            "sqlVmResourceId": row.get("sqlVmResourceId") or None,
            "status": row.get("sqlRegistrationStatus"),
            "sqlProvisioningState": row.get("sqlObjectProvisioningState") or None,
        },
        "extension": {
            "resourceId": row.get("extensionResourceId") or None,
            "presence": row.get("extensionPresence"),
            "provisioningState": row.get("extensionProvisioningState") or None,
            "requestedVersion": row.get("requestedHandlerVersion") or None,
            "installedVersion": row.get("sqlIaasAgentVersion") or None,
            "latestRegionalVersion": row.get("latestRegionalVersion") or None,
            "versionAssessment": row.get("versionAssessment"),
            "esuMinimumVersion": "2.0.227.1",
            "esuMinimumVersionStatus": row.get("esuMinimumVersionStatus"),
            "sqlObjectEnableAutomaticUpgrade": boolean("sqlObjectEnableAutomaticUpgrade"),
            "extensionEnableAutomaticUpgrade": boolean("extensionEnableAutomaticUpgrade"),
            "extensionAutoUpgradeMinorVersion": boolean("extensionAutoUpgradeMinorVersion"),
            "errors": json.loads(row.get("extensionErrors") or "[]"),
        },
        "inventory": {
            "source": row.get("inventorySource"),
            "reliability": row.get("inventoryReliability"),
            "completeness": "Unverified",
            "lastInventoryUploadTime": row.get("lastInventoryUploadTime") or None,
            "extensionMetadataTime": row.get("runtimeSqlTimestamp") or None,
            "extensionReportedInstances": json.loads(row.get("runtimeSqlInstances") or "[]"),
            "instanceInventory": json.loads(row.get("instanceInventoryEvidence") or "[]"),
            "registeredImageVersion": row.get("registeredImageVersion") or None,
            "registeredImageEdition": row.get("registeredImageEdition") or None,
            "vmSize": row.get("vmSize") or None,
            "vcpuCount": row.get("vcpuCount") or None,
            "availableVcpuCount": row.get("availableVcpuCount") or None,
            "identityType": row.get("identityType") or None,
            "networkConnectivity": "Not tested",
        },
        "prerequisites": {
            "systemAssignedIdentity": boolean("systemAssignedIdentity"),
            "azureArcDataRegistrationState": row.get("arcDataRegistrationState") or None,
            "azureArcDataCheckedUtc": row.get("arcDataCheckedUtc") or None,
            "azureArcDataLookupError": row.get("arcDataLookupError") or None,
            "sqlManagement": row.get("sqlManagement") or None,
            "sqlIaasManageability": boolean("sqlIaasManageability"),
            "sqlIaasManageabilityBasis": "Extension settings SqlManagement.IsEnabled; not an independent OS service check",
            "sqlIaasManageabilityError": row.get("sqlIaasManageabilityError") or None,
            "sqlIaasAgentServiceStatus": row.get("sqlIaasAgentServiceStatus") or None,
            "inventoryExtensionMinimumVersion": "2.0.226.0",
            "inventoryExtensionMinimumVersionStatus": row.get("inventoryMinimumVersionStatus") or None,
            "inventoryRegionSupported": boolean("inventoryRegionSupported"),
            "regionSupportCheck": "Not assessed; static region checks disabled",
            "inventoryUploadEnabled": boolean("inventoryUploadEnabled"),
            "inventoryUploadBasis": row.get("inventoryUploadBasis") or None,
            "inventoryUploadError": row.get("inventoryUploadError") or None,
            "networkConnectivity": "Not tested",
        },
        "esu": {
            "candidate2016": boolean("esu2016Candidate"),
            "candidateBasis": "Detected SQL version/edition; inventory completeness assessed separately",
            "configured": boolean("esuConfigured"),
            "configurationUpdatedAt": row.get("esuLastUpdatedTimestamp") or None,
            "extensionReportedFlag": boolean("esuRuntimeSubscribed"),
            "extensionReportedStatus": row.get("esuRuntimeStatus") or None,
            "sqlProductLevel": row.get("runtimeSqlProductLevel") or None,
            "patchCompliance": "Not tested",
        },
        "collection": {
            "extensionReadUtc": row.get("extensionReadUtc") or None,
            "catalogCheckedUtc": row.get("catalogCheckedUtc") or None,
            "catalogError": row.get("catalogError") or None,
            "details": row.get("details") or None,
        },
    }
    value = json.dumps(payload, ensure_ascii=True, separators=(",", ":"))
    if len(value) > 32767:
        raise ValueError(f"Diagnostics JSON exceeds Excel cell limit for {row.get('name')}")
    return value


def _add_azure_vm_worksheet(
    workbook: Workbook, rows: list[dict[str, str]], include_business_entity: bool,
) -> None:
    fields = _inventory_fields(AZURE_VM_REPORT_FIELDS, include_business_entity)
    display_rows = []
    for row in rows:
        display = dict(row)
        for field in ("esu2016Candidate", "esuConfigured", "systemAssignedIdentity"):
            display[field] = {"true": "Yes", "false": "No"}.get(row.get(field, ""), "Unknown")
        display["arcDataRegistrationState"] = row.get("arcDataRegistrationState") or "Unknown"
        display["sqlIaasManageability"] = {
            "true": "Enabled", "false": "Disabled",
        }.get(row.get("sqlIaasManageability", ""), "Unknown")
        display["sqlConfigurations"] = row.get("sqlConfigurations") or "Unknown"
        display["sqlIaasAgentVersion"] = row.get("sqlIaasAgentVersion") or "Unknown"
        display["latestRegionalVersion"] = row.get("latestRegionalVersion") or "Unknown"
        display["diagnostics"] = _diagnostics_json(row)
        display_rows.append(display)
    _add_worksheet(workbook, AZURE_VM_SHEET, fields, display_rows)
    worksheet = workbook[AZURE_VM_SHEET]
    headers = dict(zip(AZURE_VM_REPORT_FIELDS, AZURE_VM_REPORT_HEADERS))
    headers["businessEntity"] = "Business entity"
    for index, field in enumerate(fields, start=1):
        worksheet.cell(1, index, headers[field])
        worksheet.cell(1, index).alignment = Alignment(wrap_text=True)
    for index, row in enumerate(rows, start=2):
        cell = worksheet.cell(index, 1)
        host_id = row.get("vmResourceId", "")
        if host_id:
            cell.hyperlink = f"https://portal.azure.com/#resource{host_id}"
            cell.style = "Hyperlink"
    worksheet.column_dimensions[get_column_letter(fields.index("diagnostics") + 1)].width = 24


def _azure_vm_summary_metrics(rows: list[dict[str, str]]) -> list[tuple[str, int]]:
    metrics = [
        ("Total Azure VM hosts", len(rows)),
        ("Extension only - SQL object missing", sum(
            row.get("sqlRegistrationStatus", "").startswith("Extension only") for row in rows
        )),
        ("SQL object only - extension missing", sum(
            row.get("extensionPresence") == "missing" for row in rows
        )),
        ("Extension lookup unknown", sum(
            row.get("extensionPresence") == "unknown" for row in rows
        )),
        ("SQL object provisioning failed", sum(
            row.get("sqlObjectProvisioningState", "").lower() == "failed" for row in rows
        )),
        ("Extension provisioning failed", sum(
            row.get("extensionProvisioningState", "").lower() == "failed" for row in rows
        )),
        ("Conflicting inventory", sum(row.get("inventoryConflict") == "true" for row in rows)),
        ("System-assigned identity missing", sum(row.get("systemAssignedIdentity") == "false" for row in rows)),
        ("System-assigned identity unknown", sum(not row.get("systemAssignedIdentity") for row in rows)),
        ("ArcData provider registration not complete", sum(
            row.get("arcDataRegistrationState", "").lower() in {"notregistered", "registering", "unregistering"}
            for row in rows
        )),
        ("ArcData provider registration unknown", sum(
            not row.get("arcDataRegistrationState") for row in rows
        )),
        ("SQL Management Service disabled", sum(row.get("sqlIaasManageability") == "false" for row in rows)),
        ("SQL Management Service unknown", sum(not row.get("sqlIaasManageability") for row in rows)),
    ]
    for field, label in (("esu2016Candidate", "ESU candidates (2016)"), ("esuConfigured", "ESU configured")):
        for value, suffix in (("true", "Yes"), ("false", "No"), ("unknown", "Unknown")):
            metrics.append((f"{label} - {suffix}", sum(
                (row.get(field) or "unknown") == value for row in rows
            )))
    return metrics


def _add_azure_vm_summary(workbook: Workbook, rows: list[dict[str, str]]) -> None:
    worksheet = workbook[COST_SUMMARY_SHEET]
    worksheet.append([])
    worksheet.append(["Azure VM inventory checks", "Host count"])
    for label, count in _azure_vm_summary_metrics(rows):
        worksheet.append([label, count])
    worksheet.append(["Collected at (UTC)", datetime.now(timezone.utc).isoformat()])
    worksheet.append(["Inventory reliability", "Upload age is shown without an arbitrary stale-age cutoff; completeness is unverified."])


def _add_worksheet(
    workbook: Workbook,
    title: str,
    fields: list[str],
    rows: list[dict[str, str]],
) -> None:
    worksheet = workbook.create_sheet(title)
    worksheet.append(fields)
    for row_number, row in enumerate(rows, start=2):
        worksheet.append([_excel_value(field, row.get(field, "")) for field in fields])
        host_id = str(row.get("vmResourceId") or row.get("hostResourceId") or "").lower()
        if host_id and title in {AZURE_VM_SHEET, ARC_SERVER_SHEET}:
            host_id_column = get_column_letter(
                COST_CALCULATION_FIELDS.index("hostId") + 1
            )
            host_id_cell = (
                f"'{COST_CALCULATIONS_SHEET}'!${host_id_column}:${host_id_column}"
            )
            for field, calculation_field in {
                "esuRetailHourlyRatePerCore": "retailHourlyRatePerCore",
                "esuEffectiveHourlyRatePerCore": "effectiveHourlyRatePerCore",
                "esuRetailMonthlyCost": "retailMonthlyCost",
                "esuEstimatedMonthlyCost": "estimatedMonthlyCost",
            }.items():
                if field in fields:
                    calculation_column = get_column_letter(
                        COST_CALCULATION_FIELDS.index(calculation_field) + 1
                    )
                    cell = worksheet.cell(row_number, fields.index(field) + 1)
                    cell.value = (
                        f'=IF(COUNTIF({host_id_cell},'
                        f'"{host_id.replace(chr(34), chr(34) * 2)}")=0,"",'
                        f'SUMIFS(\'{COST_CALCULATIONS_SHEET}\'!'
                        f'${calculation_column}:${calculation_column},{host_id_cell},'
                        f'"{host_id.replace(chr(34), chr(34) * 2)}"))'
                    )

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for index, field in enumerate(fields, start=1):
        values = [field, *(str(row.get(field, "")) for row in rows)]
        worksheet.column_dimensions[get_column_letter(index)].width = min(
            max(len(value) for value in values) + 2,
            60,
        )
    _format_numeric_columns(worksheet, fields, 2)


INTEGER_FIELDS = {
    "hostCount",
    "instanceCount",
    "meteredCoreCount",
    "esuMeteredCoreCount",
    "sqlInstanceCount",
    "discoveredSqlEngineInstanceCount",
    "vcpuCount",
    "availableVcpuCount",
    "physicalCoreCount",
    "logicalCoreCount",
    "vCoreCount",
    "instanceCoreCount",
    "applicableEsuLicenseCount",
}
COST_FIELDS = {
    "retailMonthlyCost",
    "estimatedMonthlyCost",
    "esuRetailMonthlyCost",
    "esuEstimatedMonthlyCost",
}
RATE_FIELDS = {
    "retrievedHourlyPricePerCore",
    "marketHourlyPricePerCore",
    "effectiveHourlyPricePerCore",
    "retailHourlyRatePerCore",
    "esuRetailHourlyRatePerCore",
    "esuEffectiveHourlyRatePerCore",
}


def _excel_value(field: str, value: Any) -> Any:
    if value in (None, ""):
        return ""
    if isinstance(value, Decimal):
        return int(value) if field in INTEGER_FIELDS else float(value)
    if field in INTEGER_FIELDS:
        try:
            return int(Decimal(str(value)))
        except (InvalidOperation, ValueError):
            return value
    return value


def _format_numeric_columns(worksheet: Any, fields: list[str], first_row: int) -> None:
    for column, field in enumerate(fields, start=1):
        if field in INTEGER_FIELDS:
            number_format = "#,##0"
        elif field in COST_FIELDS:
            number_format = "#,##0.00"
        elif field in RATE_FIELDS:
            number_format = "#,##0.0000"
        elif field == "discountPercent":
            number_format = "0.00%"
        elif field in {"estimationHours", "esuEstimationHours"}:
            number_format = "#,##0.00"
        else:
            continue
        for row in range(first_row, worksheet.max_row + 1):
            worksheet.cell(row, column).number_format = number_format


def _style_table(worksheet: Any, fields: list[str], table_name: str) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
    worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1:
        table = Table(
            displayName=table_name,
            ref=f"A1:{get_column_letter(len(fields))}{worksheet.max_row}",
        )
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False
        )
        worksheet.add_table(table)
    for index, field in enumerate(fields, start=1):
        values = [str(worksheet.cell(row, index).value or "") for row in range(1, worksheet.max_row + 1)]
        worksheet.column_dimensions[get_column_letter(index)].width = min(
            max(len(value) for value in values) + 2, 60
        )


def _pricing_key(sku_name: str, price_type: str) -> str:
    return f"{sku_name}|{price_type}"


def _add_pricing_parameters_worksheet(
    workbook: Workbook,
    prices: dict[tuple[str, str], dict[str, Any]],
    currency: str,
) -> None:
    worksheet = workbook.create_sheet(PRICING_PARAMETERS_SHEET, 1)
    worksheet.append(PRICING_PARAMETER_FIELDS)
    for row_number, (sku_name, price_type) in enumerate(
        (
            (sku, price_type)
            for sku in sorted(set(ESU_SKUS.values()))
            for price_type in ("Consumption", "DevTestConsumption")
        ),
        start=2,
    ):
        price = prices.get((sku_name, price_type), {})
        retrieved = _decimal_or_none(price.get("retailPrice"))
        worksheet.append(
            [
                _pricing_key(sku_name, price_type),
                sku_name,
                price_type,
                currency,
                float(retrieved) if retrieved is not None else "",
                float(retrieved) if retrieved is not None else "",
                0,
                f'=IF(F{row_number}="","",F{row_number}*(1-G{row_number}))',
                str(price.get("effectiveStartDate", "")),
                str(price.get("meterId", "")),
                "Retrieved" if price else "Price not found - enter market price",
            ]
        )
        worksheet.cell(row_number, 6).fill = PatternFill("solid", fgColor="FFF2CC")
        worksheet.cell(row_number, 7).fill = PatternFill("solid", fgColor="FFF2CC")
    _style_table(worksheet, PRICING_PARAMETER_FIELDS, "PricingParameters")
    _format_numeric_columns(worksheet, PRICING_PARAMETER_FIELDS, 2)


def _add_cost_calculations_worksheet(
    workbook: Workbook, lines: list[dict[str, Any]]
) -> None:
    worksheet = workbook.create_sheet(COST_CALCULATIONS_SHEET, 2)
    worksheet.append(COST_CALCULATION_FIELDS)
    parameter_key_range = f"'{PRICING_PARAMETERS_SHEET}'!$A:$A"
    parameter_market_range = f"'{PRICING_PARAMETERS_SHEET}'!$F:$F"
    parameter_effective_range = f"'{PRICING_PARAMETERS_SHEET}'!$H:$H"
    columns = {
        field: get_column_letter(index)
        for index, field in enumerate(COST_CALCULATION_FIELDS, start=1)
    }
    for row_number, line in enumerate(lines, start=2):
        values = {
            **line,
            "instanceCount": len(line["instanceIds"]),
        }
        worksheet.append(
            [_excel_value(field, values.get(field, "")) for field in COST_CALCULATION_FIELDS]
        )
        retail_key = _pricing_key(str(line["skuName"]), "Consumption")
        effective_key = _pricing_key(str(line["skuName"]), str(line["priceType"]))
        retail_rate_column = columns["retailHourlyRatePerCore"]
        effective_rate_column = columns["effectiveHourlyRatePerCore"]
        retail_cost_column = columns["retailMonthlyCost"]
        estimated_cost_column = columns["estimatedMonthlyCost"]
        treatment_column = columns["chargeTreatment"]
        cores_column = columns["meteredCoreCount"]
        hours_column = columns["estimationHours"]
        worksheet[f"{retail_rate_column}{row_number}"] = (
            f'=IFERROR(INDEX({parameter_market_range},MATCH("{retail_key}",'
            f'{parameter_key_range},0)),"")'
        )
        worksheet[f"{effective_rate_column}{row_number}"] = (
            f'=IF(OR({treatment_column}{row_number}="Free Azure VM benefit",'
            f'{treatment_column}{row_number}="Physical-core license"),0,'
            f'IF({treatment_column}{row_number}="Unknown","",'
            f'IFERROR(INDEX({parameter_effective_range},'
            f'MATCH("{effective_key}",{parameter_key_range},0)),"")))'
        )
        worksheet[f"{retail_cost_column}{row_number}"] = (
            f'=IF(OR({retail_rate_column}{row_number}="",'
            f'{cores_column}{row_number}=""),"",'
            f'{retail_rate_column}{row_number}*{cores_column}{row_number}*'
            f'{hours_column}{row_number})'
        )
        worksheet[f"{estimated_cost_column}{row_number}"] = (
            f'=IF(OR({effective_rate_column}{row_number}="",'
            f'{cores_column}{row_number}=""),"",'
            f'{effective_rate_column}{row_number}*{cores_column}{row_number}*'
            f'{hours_column}{row_number})'
        )
    _style_table(worksheet, COST_CALCULATION_FIELDS, "CostCalculations")
    _format_numeric_columns(worksheet, COST_CALCULATION_FIELDS, 2)
    worksheet.sheet_state = "hidden"


def _add_cost_summary_worksheet(
    workbook: Workbook,
    rows: list[dict[str, Any]],
    lines: list[dict[str, Any]],
    gap_rows: list[dict[str, Any]],
    currency: str,
    as_of: date | None = None,
) -> None:
    worksheet = workbook.create_sheet(COST_SUMMARY_SHEET, 0)
    worksheet.append(["SQL Server Summary"])
    worksheet["A1"].font = Font(bold=True, size=14)
    report_date = as_of or date.today()

    distinct_hosts = {
        (str(line["deploymentType"]), str(line["hostId"]))
        for line in lines
        if line["hostId"]
    }
    distinct_instances = {
        instance_id for line in lines for instance_id in line["instanceIds"]
    }
    calculation_last_row = max(2, len(lines) + 1)
    calculation_columns = {
        field: get_column_letter(index)
        for index, field in enumerate(COST_CALCULATION_FIELDS, start=1)
    }
    retail_cost_column = calculation_columns["retailMonthlyCost"]
    estimated_cost_column = calculation_columns["estimatedMonthlyCost"]
    gap_host_counts = {
        deployment_type: sum(
            row["hostCount"]
            for row in gap_rows
            if row["deploymentType"] == deployment_type
        )
        for deployment_type in ("Azure VM", "Arc")
    }
    metrics = [
        ("Distinct eligible hosts", len(distinct_hosts)),
        ("Distinct eligible instances", len(distinct_instances)),
        ("Azure VM hosts with estimate gaps", gap_host_counts["Azure VM"]),
        ("Arc hosts with estimate gaps", gap_host_counts["Arc"]),
        (
            "Estimated monthly cost",
            f"=SUM('{COST_CALCULATIONS_SHEET}'!"
            f"{estimated_cost_column}2:{estimated_cost_column}{calculation_last_row})",
        ),
        (
            "Avoided monthly retail cost",
            f"=SUM('{COST_CALCULATIONS_SHEET}'!"
            f"{retail_cost_column}2:{retail_cost_column}{calculation_last_row})"
            f"-SUM('{COST_CALCULATIONS_SHEET}'!"
            f"{estimated_cost_column}2:{estimated_cost_column}{calculation_last_row})",
        ),
        ("Currency", currency),
        ("Estimation hours", ESU_ESTIMATION_HOURS),
    ]
    worksheet.append([])
    worksheet.append(["Metric", "Value"])
    for label, value in metrics:
        worksheet.append([label, value])

    gap_title_row = worksheet.max_row + 2
    worksheet.cell(gap_title_row, 1, "Estimate gaps")
    worksheet.cell(gap_title_row, 1).font = Font(bold=True, size=12)
    worksheet.append(ESTIMATE_GAP_FIELDS)
    gap_fields_row = worksheet.max_row
    for row in gap_rows:
        worksheet.append([row.get(field, "") for field in ESTIMATE_GAP_FIELDS])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for row_number in (3, gap_fields_row):
        for cell in worksheet[row_number]:
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
    versions = sorted(
        {str(row["sqlVersion"]) for row in rows if row.get("sqlVersion")},
        key=lambda value: int(value) if value.isdigit() else 9999,
    )
    for version in versions:
        lifecycle = SQL_SERVER_LIFECYCLE.get(version)
        title_row = worksheet.max_row + 2
        worksheet.cell(title_row, 1, f"SQL Server {version}")
        worksheet.cell(title_row, 1).font = Font(bold=True, size=13)
        worksheet.cell(title_row, 2, _lifecycle_status(version, report_date))
        worksheet.cell(title_row, 2).font = Font(bold=True)
        worksheet.cell(title_row, 3, "Status as of")
        worksheet.cell(title_row, 4, report_date.isoformat())
        if lifecycle:
            lifecycle_values = (
                ("Release date", lifecycle["releaseDate"]),
                ("Mainstream support end", lifecycle["mainstreamEndDate"]),
                ("Extended support end", lifecycle["extendedEndDate"]),
                ("ESU end", lifecycle["esuEndDate"] or "Not published"),
            )
            lifecycle_row = title_row + 1
            for index, (label, value) in enumerate(lifecycle_values):
                column = index * 2 + 1
                worksheet.cell(lifecycle_row, column, label).font = Font(bold=True)
                worksheet.cell(lifecycle_row, column + 1, value.isoformat() if isinstance(value, date) else value)
            source_cell = worksheet.cell(lifecycle_row, 9, "Microsoft Lifecycle")
            source_cell.hyperlink = str(lifecycle["source"])
            source_cell.style = "Hyperlink"
        else:
            worksheet.cell(title_row + 1, 1, "Lifecycle dates unavailable")

        fields_row = title_row + 2
        for column, field in enumerate(VERSION_SUMMARY_FIELDS, start=1):
            cell = worksheet.cell(fields_row, column, field)
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        version_rows = [row for row in rows if str(row["sqlVersion"]) == version]
        first_data_row = fields_row + 1
        for row in version_rows:
            worksheet.append([_excel_value(field, row.get(field, "")) for field in VERSION_SUMMARY_FIELDS])
            row_number = worksheet.max_row
            if row["chargeTreatment"] != "Not applicable":
                criteria = {
                    calculation_columns["deploymentType"]: row["deploymentType"],
                    calculation_columns["sqlVersion"]: version,
                    calculation_columns["pricingEdition"]: row["pricingEdition"],
                    calculation_columns["chargeTreatment"]: row["chargeTreatment"],
                    calculation_columns["pricingStatus"]: row["pricingStatus"],
                }
                criteria_args = ",".join(
                    f"'{COST_CALCULATIONS_SHEET}'!${column}$2:${column}${calculation_last_row},"
                    f'"{str(value).replace(chr(34), chr(34) * 2)}"'
                    for column, value in criteria.items()
                )
                for field in (
                    "meteredCoreCount",
                    "retailMonthlyCost",
                    "estimatedMonthlyCost",
                ):
                    sum_column = calculation_columns[field]
                    output_column = VERSION_SUMMARY_FIELDS.index(field) + 1
                    worksheet.cell(row_number, output_column).value = (
                        f'=SUMIFS(\'{COST_CALCULATIONS_SHEET}\'!${sum_column}$2:'
                        f'${sum_column}${calculation_last_row},{criteria_args})'
                    )
                for field in (
                    "retailHourlyRatePerCore",
                    "effectiveHourlyRatePerCore",
                ):
                    source_column = calculation_columns[field]
                    output_column = VERSION_SUMMARY_FIELDS.index(field) + 1
                    worksheet.cell(row_number, output_column).value = (
                        f'=IFERROR(AVERAGEIFS(\'{COST_CALCULATIONS_SHEET}\'!${source_column}$2:'
                        f'${source_column}${calculation_last_row},{criteria_args}),"")'
                    )
        last_data_row = worksheet.max_row
        table = Table(
            displayName=f"SqlServer{re.sub(r'[^A-Za-z0-9]', '', version)}Summary",
            ref=f"A{fields_row}:{get_column_letter(len(VERSION_SUMMARY_FIELDS))}{last_data_row}",
        )
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
            showRowStripes=True, showColumnStripes=False,
        )
        worksheet.add_table(table)
        worksheet.row_dimensions[fields_row].height = 42
        for column, field in enumerate(VERSION_SUMMARY_FIELDS, start=1):
            if field in INTEGER_FIELDS:
                number_format = "#,##0"
            elif field in COST_FIELDS:
                number_format = "#,##0.00"
            elif field in RATE_FIELDS:
                number_format = "#,##0.0000"
            elif field == "estimationHours":
                number_format = "#,##0.00"
            else:
                continue
            for row_number in range(first_data_row, last_data_row + 1):
                worksheet.cell(row_number, column).number_format = number_format

    worksheet.append([])
    worksheet.append([
        "Interpretation",
        "ESU candidates, configuration and license metadata do not verify entitlement, billing, or installed patches.",
    ])
    worksheet.append([
        "Inventory counts",
        "Hosts are distinct within each edition/version row, not across rows. Blank instance counts mean insufficient evidence.",
    ])
    worksheet.freeze_panes = "A4"
    compact_widths = [
        16, 16, 22, 26, 11, 12, 13,
        18, 18, 18, 18, 10, 14, 20, 20,
    ]
    for index, width in enumerate(compact_widths, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = width
    worksheet.row_dimensions[gap_fields_row].height = 30
    worksheet["B6"].number_format = "#,##0.00"
    worksheet["B7"].number_format = "#,##0.00"


def _inventory_azure_vms(
    credential: TokenCredential,
    subscription_ids: list[str] | None,
    workers: int,
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    logging.info("Searching for SQL Server (all versions) on Azure Virtual Machines")
    registrations = run_graph_query(
        SQL_VM_QUERY_TEMPLATE,
        credential,
        subscription_ids=subscription_ids,
    )
    extensions = run_graph_query(
        SQL_IAAS_EXTENSION_QUERY, credential, subscription_ids=subscription_ids,
    )
    records = _merge_sql_vm_hosts(registrations, extensions)
    all_instances = run_graph_query(
        AZURE_VM_SQL_QUERY,
        credential,
        subscription_ids=subscription_ids,
    )
    instances_by_host: dict[str, list[dict[str, Any]]] = {}
    for instance in all_instances:
        host_id = str(instance.get("hostResourceId", "")).lower()
        instances_by_host.setdefault(host_id, []).append(instance)
    logging.info(
        "Found %d SQL VM registration(s), %d SQL IaaS extension(s), %d host(s) and %d discovered instance(s)",
        len(registrations),
        len(extensions),
        len(records),
        len(all_instances),
    )

    vm_size_capabilities = _vm_size_capabilities(records, credential, workers)
    catalogs = _regional_extension_catalogs(records, credential, workers)
    providers = _arcdata_provider_states(records, credential, workers)
    for record in records:
        record.update(providers[str(record["subscriptionId"]).lower()])
        record.update(catalogs.get(str(record.get("location", "")).lower(), {
            "catalogError": "VM region unavailable; catalog not queried",
        }))
        key = (
            str(record.get("location", "")).lower(),
            str(record.get("vmSize", "")).lower(),
        )
        vcpu_count, available_vcpu_count = vm_size_capabilities.get(key, (None, None))
        record["vcpuCount"] = vcpu_count
        record["availableVcpuCount"] = available_vcpu_count

    rows: list[dict[str, str] | None] = [None] * len(records)
    with (
        Progress(
            TextColumn("SQL IaaS extension reads"), BarColumn(),
            TextColumn("{task.percentage:>3.0f}%"), MofNCompleteColumn(),
            TimeElapsedColumn(), console=REPORT_CONSOLE, refresh_per_second=4,
        ) as progress,
        ThreadPoolExecutor(max_workers=workers) as executor,
    ):
        task = progress.add_task("SQL VM inventory", total=len(records))
        futures = {
            executor.submit(
                _enrich_vm,
                record,
                credential,
                instances_by_host.get(
                    str(record.get("vmResourceId", "")).lower(), []
                ),
            ): index
            for index, record in enumerate(records)
        }
        for future in as_completed(futures):
            index = futures[future]
            rows[index] = future.result()
            progress.advance(task)
    vm_rows = [row for row in rows if row is not None]
    vm_rows_by_id = {
        row["vmResourceId"].lower(): row for row in vm_rows if row["vmResourceId"]
    }
    instance_rows = [
        _azure_vm_instance_row(instance, vm_rows_by_id[host_id])
        for instance in all_instances
        if (host_id := str(instance.get("hostResourceId", "")).lower())
        in vm_rows_by_id
    ]
    logging.info(
        "SQL VM inventory completed: %d/%d hosts processed; %d hosts included",
        len(vm_rows), len(records), len(vm_rows),
    )
    for label, count in _azure_vm_summary_metrics(vm_rows):
        logging.info("%s: %d", label, count)
    return vm_rows, instance_rows


def _inventory_arc_sql(
    credential: TokenCredential,
    subscription_ids: list[str] | None,
    workers: int,
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    logging.info("Searching for SQL Server (all versions) enabled by Azure Arc")
    servers = run_graph_query(
        ARC_SERVER_QUERY,
        credential,
        subscription_ids=subscription_ids,
    )
    all_instances = run_graph_query(
        ARC_SQL_QUERY,
        credential,
        subscription_ids=subscription_ids,
    )
    sql_host_ids = {
        str(record.get("hostResourceId", "")).lower()
        for record in all_instances
        if record.get("hostResourceId")
    }
    sql_servers = [
        server
        for server in servers
        if str(server.get("hostResourceId", "")).lower() in sql_host_ids
    ]
    logging.info(
        "Found %d Arc-enabled SQL Server instance(s) on %d host(s)",
        len(all_instances),
        len(sql_servers),
    )
    started = perf_counter()
    logging.info("Reading Arc ESU licenses from Resource Graph")
    licenses = run_graph_query(ARC_ESU_LICENSE_QUERY, credential)
    logging.info(
        "Read %d Arc ESU license(s) in %.1fs; reading Arc SQL extension evidence",
        len(licenses), perf_counter() - started,
    )
    started = perf_counter()
    extension_records = run_graph_query(
        ARC_SQL_EXTENSION_QUERY,
        credential,
        subscription_ids=subscription_ids,
    )
    logging.info(
        "Read %d Arc SQL extension record(s) in %.1fs",
        len(extension_records), perf_counter() - started,
    )
    host_statuses = {
        str(record.get("hostResourceId", "")).lower(): _arc_extension_status(record)
        for record in extension_records
        if record.get("hostResourceId")
    }
    missing_extension_status = {
        "esuRuntimeStatus": "SQL Server extension not found",
        "details": "HTTP Error 404: Not Found",
    }

    instances_by_host: dict[str, list[dict[str, Any]]] = {}
    for instance in all_instances:
        host_id = str(instance.get("hostResourceId", "")).lower()
        instances_by_host.setdefault(host_id, []).append(instance)

    servers_by_id = {
        str(server.get("hostResourceId", "")).lower(): server for server in servers
    }
    server_rows = [
        _summarize_arc_server(
            server,
            instances_by_host[str(server.get("hostResourceId", "")).lower()],
            host_statuses.get(
                str(server.get("hostResourceId", "")).lower(),
                missing_extension_status,
            ),
            licenses,
        )
        for server in sql_servers
    ]
    instance_rows = [
        _arc_instance_row(
            instance,
            servers_by_id.get(str(instance.get("hostResourceId", "")).lower()),
            host_statuses.get(
                str(instance.get("hostResourceId", "")).lower(),
                missing_extension_status,
            ),
            licenses,
        )
        for instance in all_instances
    ]
    return server_rows, instance_rows


def main() -> None:
    args = _parse_args()
    if args.workers < 1:
        raise SystemExit("--workers must be at least 1")

    logging.basicConfig(
        level=logging.INFO, format="%(message)s",
        handlers=[RichHandler(console=REPORT_CONSOLE, show_time=False, show_path=False)],
    )
    for logger_name in AZURE_LOGGERS:
        logging.getLogger(logger_name).setLevel(logging.WARNING)
    auth = create_auth_context(
        source=args.credential_source, tenant_id=args.tenant_id, cache_tokens=True,
    )
    logging.info(
        "Authentication source: %s; tenant: %s (%s)",
        auth.source, auth.tenant_id,
        "explicit" if args.tenant_id is not None else "current default",
    )
    credential = auth.credential

    include_azure_vms = not args.only_sql_server_enabled_by_azure_arc
    include_arc_sql = not args.only_sql_server_on_azure_virtual_machines
    azure_vm_rows, azure_vm_instance_rows = (
        _inventory_azure_vms(
            credential, args.subscription_ids, args.workers
        )
        if include_azure_vms
        else ([], [])
    )
    arc_server_rows, arc_instance_rows = (
        _inventory_arc_sql(
            credential, args.subscription_ids, args.workers
        )
        if include_arc_sql
        else ([], [])
    )
    include_business_entity = args.business_entity_method is not None
    if include_business_entity:
        method = BUSINESS_ENTITY_METHODS[args.business_entity_method]
        started = perf_counter()
        logging.info("Reading business-entity mapping using %s", args.business_entity_method)
        business_entity_mapping = get_business_entity_mapping(
            method,
            credential=credential,
        )
        for rows in (
            azure_vm_rows,
            azure_vm_instance_rows,
            arc_server_rows,
            arc_instance_rows,
        ):
            _add_business_entity_to_rows(rows, business_entity_mapping)
        logging.info("Business-entity enrichment completed in %.1fs", perf_counter() - started)
    try:
        started = perf_counter()
        logging.info("Reading SQL ESU retail prices in %s", args.pricing_currency)
        prices = _fetch_esu_retail_prices(args.pricing_currency)
        logging.info(
            "Found %d current SQL ESU retail price(s) in %.1fs",
            len(prices), perf_counter() - started,
        )
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        logging.warning("SQL ESU retail prices unavailable: %s", exc)
        prices = {}

    started = perf_counter()
    logging.info("Calculating SQL ESU estimates and inventory summaries")
    pricing_lines = _apply_pricing_to_hosts(
        "Azure VM",
        azure_vm_rows,
        azure_vm_instance_rows,
        prices,
        args.pricing_currency,
    )
    pricing_lines.extend(
        _apply_pricing_to_hosts(
            "Arc",
            arc_server_rows,
            arc_instance_rows,
            prices,
            args.pricing_currency,
        )
    )
    cost_summary_rows = _build_inventory_summary_rows(
        azure_vm_rows,
        azure_vm_instance_rows,
        arc_server_rows,
        arc_instance_rows,
        pricing_lines,
        args.pricing_currency,
    )
    estimate_gap_rows = _build_estimate_gap_rows(
        azure_vm_rows, arc_server_rows, pricing_lines
    )
    logging.info("SQL ESU estimates and summaries completed in %.1fs", perf_counter() - started)

    started = perf_counter()
    logging.info("Building Excel workbook")
    workbook = Workbook()
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    workbook.remove(workbook.active)
    _add_cost_summary_worksheet(
        workbook,
        cost_summary_rows,
        pricing_lines,
        estimate_gap_rows,
        args.pricing_currency,
    )
    _add_pricing_parameters_worksheet(workbook, prices, args.pricing_currency)
    _add_cost_calculations_worksheet(workbook, pricing_lines)
    if include_azure_vms:
        _add_azure_vm_summary(workbook, azure_vm_rows)
        _add_azure_vm_worksheet(workbook, azure_vm_rows, include_business_entity)
        _add_worksheet(
            workbook,
            AZURE_VM_SQL_SHEET,
            _inventory_fields(AZURE_VM_INSTANCE_FIELDS, include_business_entity),
            azure_vm_instance_rows,
        )
    if include_arc_sql:
        _add_worksheet(
            workbook,
            ARC_SERVER_SHEET,
            _inventory_fields(ARC_SERVER_FIELDS, include_business_entity),
            arc_server_rows,
        )
        _add_worksheet(
            workbook,
            ARC_SQL_SHEET,
            _inventory_fields(ARC_INSTANCE_FIELDS, include_business_entity),
            arc_instance_rows,
        )
    logging.info("Excel workbook built in %.1fs; saving to %s", perf_counter() - started, args.output)
    started = perf_counter()
    args.output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(args.output)
    logging.info("Excel workbook saved in %.1fs", perf_counter() - started)

    logging.info(
        "Wrote %d Azure VM row(s), %d Arc server row(s), and %d Arc SQL instance row(s) to %s",
        len(azure_vm_rows),
        len(arc_server_rows),
        len(arc_instance_rows),
        args.output.resolve(),
    )


if __name__ == "__main__":
    main()