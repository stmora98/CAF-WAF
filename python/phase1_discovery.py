"""Azure WAF/CAF Discovery - Python port of Invoke-AzureDiscovery-CloudShell.ps1.

Runs Azure Resource Graph queries across every enabled subscription and exports one
Excel workbook (matches the PowerShell version's sheet names/columns 1:1 so
generate-dashboard.py can consume either output interchangeably).
"""
from __future__ import annotations

import bootstrap
bootstrap.ensure_dependencies()

from datetime import datetime, timezone

from azure.core.exceptions import HttpResponseError
from azure.keyvault.certificates import CertificateClient
from azure.keyvault.secrets import SecretClient

from common.auth import get_credential
from collection_io import collection_phase, QuerySheets, ordered_map, prefetch, resolve_subscription_ids, run_query
from common.excelio import add_sheet, make_output_path, new_workbook, save
from common.vnet_exposure import collect_exposure_rows
from common import vnet_exposure


@collection_phase
def run(credential=None, subscription_ids=None) -> str:
    credential = credential or get_credential()
    subscription_ids = subscription_ids or resolve_subscription_ids(credential)
    output_path = make_output_path("AzureDiscovery")
    wb = new_workbook()

    print("\n=== Azure WAF/CAF Discovery ===")
    print(f"Output: {output_path}\n")
    print("Querying environment...")

    q = QuerySheets(credential, subscription_ids, wb, "No resources found")

    q("Subscriptions", """
resourcecontainers
| where type == "microsoft.resources/subscriptions"
| project id, subscriptionId, name, state=properties.state, tags
| order by name asc""")

    q("ResourceGroups", """
resourcecontainers
| where type == "microsoft.resources/subscriptions/resourcegroups"
| project id, name, location, subscriptionId, tags, provisioningState=properties.provisioningState
| order by subscriptionId asc, name asc""")

    q("ResourceSummary", """
resources
| summarize Count=count() by type, location
| order by Count desc""")

    q("VMs", """
resources
| where type == "microsoft.compute/virtualmachines"
| extend vmSize = properties.hardwareProfile.vmSize,
         osType = properties.storageProfile.osDisk.osType,
         osSku = properties.storageProfile.imageReference.sku,
         powerState = properties.extended.instanceView.powerState.displayStatus,
         zone = tostring(zones[0])
| project id, name, resourceGroup, subscriptionId, location, vmSize, osType, osSku, powerState, zone, tags
| order by name asc""")

    q("AppServices", """
resources
| where type in ("microsoft.web/sites", "microsoft.web/serverfarms")
| extend kind_=kind, state=properties.state, httpsOnly=properties.httpsOnly
| project id, name, type, resourceGroup, subscriptionId, location, kind_, state, httpsOnly, tags
| order by type asc, name asc""")

    q("AKS", """
resources
| where type == "microsoft.containerservice/managedclusters"
| extend k8sVersion = properties.kubernetesVersion,
         nodeCount = toint(properties.agentPoolProfiles[0]["count"]),
         nodeVmSize = properties.agentPoolProfiles[0].vmSize,
         networkPlugin = properties.networkProfile.networkPlugin,
         tier = sku.tier
| project id, name, resourceGroup, subscriptionId, location, k8sVersion, nodeCount, nodeVmSize, networkPlugin, tier, tags
| order by name asc""")

    q("VNets", """
resources
| where type == "microsoft.network/virtualnetworks"
| extend addressSpace = tostring(properties.addressSpace.addressPrefixes),
         subnets = array_length(properties.subnets),
         ddosProtection = properties.enableDdosProtection
| project id, name, resourceGroup, subscriptionId, location, addressSpace, subnets, ddosProtection, tags
| order by name asc""")

    q("NSGs", """
resources
| where type == "microsoft.network/networksecuritygroups"
| extend rules = array_length(properties.securityRules),
         associatedSubnets = array_length(properties.subnets),
         associatedNICs = array_length(properties.networkInterfaces)
| project id, name, resourceGroup, subscriptionId, location, rules, associatedSubnets, associatedNICs, tags
| order by name asc""")

    q("LoadBalancers", """
resources
| where type in ("microsoft.network/loadbalancers",
                 "microsoft.network/applicationgateways",
                 "microsoft.network/frontdoors",
                 "microsoft.cdn/profiles")
| extend skuName = sku.name, skuTier = sku.tier
| project id, name, type, resourceGroup, subscriptionId, location, skuName, skuTier, tags
| order by type asc, name asc""")

    q("Firewalls", """
resources
| where type in ("microsoft.network/azurefirewalls",
                 "microsoft.network/firewallpolicies",
                 "microsoft.network/applicationgatewaywebapplicationfirewallpolicies")
| extend skuName = sku.name, skuTier = sku.tier, threatIntel = properties.threatIntelMode
| project id, name, type, resourceGroup, subscriptionId, location, skuName, skuTier, threatIntel, tags
| order by type asc, name asc""")

    q("PrivateEndpoints", """
resources
| where type == "microsoft.network/privateendpoints"
| extend target = tostring(properties.privateLinkServiceConnections[0].properties.privateLinkServiceId),
         status = properties.privateLinkServiceConnections[0].properties.privateLinkServiceConnectionState.status
| project id, name, resourceGroup, subscriptionId, location, target, status, tags
| order by name asc""")

    q("PublicIPs", """
resources
| where type == "microsoft.network/publicipaddresses"
| extend ip = properties.ipAddress,
         allocation = properties.publicIPAllocationMethod,
         skuName = sku.name,
         associatedTo = coalesce(tostring(properties.ipConfiguration.id), "Unassociated")
| project id, name, resourceGroup, subscriptionId, location, ip, allocation, skuName, associatedTo, tags
| order by name asc""")

    # Which VNets actually host internet-reachable public IPs (used to prioritize DDoS Protection
    # findings). A failure here only skips the sheet; the dashboard falls back to its default.
    q.flush()
    try:
        exposure_queries = [vnet_exposure.NIC_QUERY, vnet_exposure.APP_GATEWAY_QUERY,
                            vnet_exposure.EDGE_SERVICES_QUERY, vnet_exposure.LB_FRONTEND_QUERY,
                            vnet_exposure.LB_NIC_MEMBERS_QUERY, vnet_exposure.LB_VMSS_MEMBERS_QUERY]
        exposure_pages = prefetch(credential, lambda query: run_query(credential, subscription_ids, query),
                                  exposure_queries)
        exposure_rows = collect_exposure_rows(lambda query: exposure_pages[query].result())
        count = add_sheet(wb, "VNetPublicExposure", exposure_rows, empty_message="No resources found")
        print(f"  [VNetPublicExposure] {count} rows")
    except HttpResponseError as exc:
        print(f"  [VNetPublicExposure] skipped: {exc.message}")
    q("DNS", """
resources
| where type in ("microsoft.network/dnszones", "microsoft.network/privatednszones")
| extend recordSets = properties.numberOfRecordSets
| project id, name, type, resourceGroup, subscriptionId, location, recordSets, tags
| order by type asc, name asc""")

    q("Storage", """
resources
| where type == "microsoft.storage/storageaccounts"
| extend skuName = sku.name, kind_=kind,
         httpsOnly = properties.supportsHttpsTrafficOnly,
         tlsVersion = properties.minimumTlsVersion,
         networkAccess = properties.networkAcls.defaultAction,
         publicBlob = properties.allowBlobPublicAccess
| project id, name, resourceGroup, subscriptionId, location, skuName, kind_, httpsOnly, tlsVersion, networkAccess, publicBlob, tags
| order by name asc""")

    q("Databases", """
resources
| where type in ("microsoft.sql/servers",
                 "microsoft.sql/servers/databases",
                 "microsoft.dbformysql/flexibleservers",
                 "microsoft.dbforpostgresql/flexibleservers",
                 "microsoft.documentdb/databaseaccounts",
                 "microsoft.cache/redis")
| extend skuName=sku.name, skuTier=sku.tier, skuCapacity=sku.capacity
| project id, name, type, resourceGroup, subscriptionId, location, skuName, skuTier, skuCapacity, tags
| order by type asc, name asc""")

    key_vaults = q("KeyVaults", """
resources
| where type == "microsoft.keyvault/vaults"
| extend sku_=properties.sku.name,
         softDelete=properties.enableSoftDelete,
         purgeProtection=properties.enablePurgeProtection,
         rbac=properties.enableRbacAuthorization,
         networkAccess=properties.networkAcls.defaultAction
| project id, name, resourceGroup, subscriptionId, location, sku_, softDelete, purgeProtection, rbac, networkAccess, tags
| order by name asc""")

    print("Checking Key Vault secret/certificate expiration...")
    now = datetime.now(timezone.utc)
    def collect_vault(vault):
        kv_rows = []
        vault_name = vault.get("name")
        vault_uri = f"https://{vault_name}.vault.azure.net"
        common_fields = {
            "ResourceGroup": vault.get("resourceGroup"),
            "SubscriptionId": vault.get("subscriptionId"),
        }
        secret_client = None
        try:
            secret_client = SecretClient(vault_url=vault_uri, credential=credential)
            for secret in secret_client.list_properties_of_secrets():
                days = round((secret.expires_on - now).total_seconds() / 86400) if secret.expires_on else None
                kv_rows.append({
                    "VaultName": vault_name, "ItemType": "Secret", "ItemName": secret.name,
                    "Enabled": secret.enabled, "ExpiresOn": secret.expires_on, "DaysUntilExpiry": days,
                    **common_fields,
                })
        except (HttpResponseError, Exception) as exc:  # missing permission or network issue shouldn't stop the run
            print(f"  ! Could not read secrets for vault {vault_name}: {exc}")
        finally:
            if secret_client is not None:
                secret_client.close()
        cert_client = None
        try:
            cert_client = CertificateClient(vault_url=vault_uri, credential=credential)
            for cert in cert_client.list_properties_of_certificates():
                days = round((cert.expires_on - now).total_seconds() / 86400) if cert.expires_on else None
                kv_rows.append({
                    "VaultName": vault_name, "ItemType": "Certificate", "ItemName": cert.name,
                    "Enabled": cert.enabled, "ExpiresOn": cert.expires_on, "DaysUntilExpiry": days,
                    **common_fields,
                })
        except (HttpResponseError, Exception) as exc:
            print(f"  ! Could not read certificates for vault {vault_name}: {exc}")
        finally:
            if cert_client is not None:
                cert_client.close()
        return kv_rows

    kv_rows = [row for rows in ordered_map(collect_vault, key_vaults) for row in rows]
    q.flush()

    count = add_sheet(
        wb, "KeyVaultExpirations", kv_rows,
        empty_message="No Key Vault secrets/certificates found (or permission unavailable - "
                       "requires Key Vault Get permission on each vault)",
    )
    print(f"  [KeyVaultExpirations] {count} rows")

    q("ManagedIdentities", """
resources
| where type == "microsoft.managedidentity/userassignedidentities"
| project id, name, resourceGroup, subscriptionId, location, tags
| order by name asc""")

    q("Monitoring", """
resources
| where type in ("microsoft.insights/components",
                 "microsoft.operationalinsights/workspaces",
                 "microsoft.insights/activitylogalerts",
                 "microsoft.insights/metricalerts",
                 "microsoft.insights/actiongroups")
| extend skuName=sku.name, retention=properties.retentionInDays
| project id, name, type, resourceGroup, subscriptionId, location, skuName, retention, tags
| order by type asc, name asc""")

    q("PolicyAssignments", """
policyresources
| where type == "microsoft.authorization/policyassignments"
| extend displayName=tostring(properties.displayName),
         enforcement=tostring(properties.enforcementMode),
         definition=tostring(properties.policyDefinitionId),
         scope_=tostring(properties.scope)
| project id, name, displayName, enforcement, definition, scope_, subscriptionId
| order by displayName asc""")

    q("BackupVaults", """
resources
| where type in ("microsoft.recoveryservices/vaults", "microsoft.dataprotection/backupvaults")
| extend skuName=sku.name, redundancy=properties.storageSettings[0].type
| project id, name, type, resourceGroup, subscriptionId, location, skuName, redundancy, tags
| order by type asc, name asc""")

    q("BackupProtectedItems", """
resources
| where type == "microsoft.recoveryservices/vaults/backupfabrics/protectioncontainers/protecteditems"
| extend friendlyName=tostring(properties.friendlyName),
         protectionStatus=tostring(properties.protectionStatus),
         lastBackupStatus=tostring(properties.lastBackupStatus),
         lastBackupTime=tostring(properties.lastBackupTime),
         policyName=tostring(properties.policyName),
         protectedItemType=tostring(properties.protectedItemType),
         workloadType=tostring(properties.workloadType)
| project id, friendlyName, protectionStatus, lastBackupStatus, lastBackupTime, policyName, protectedItemType, workloadType, resourceGroup, subscriptionId
| order by protectionStatus asc""")

    q("ResourceHealthEvents", """
resources
| where type == "microsoft.resourcehealth/events"
| extend eventType=tostring(properties.eventType),
         status=tostring(properties.status),
         title_=tostring(properties["title"]),
         summary=tostring(properties.summary),
         level=tostring(properties.level),
         impactStartTime=tostring(properties.impactStartTime),
         impactMitigationTime=tostring(properties.impactMitigationTime)
| project id, title_, eventType, status, level, impactStartTime, impactMitigationTime, summary, subscriptionId
| order by impactStartTime desc""")

    q("UnattachedDisks", """
resources
| where type == "microsoft.compute/disks"
| where isnull(managedBy) or managedBy == ""
| extend diskSizeGB=toint(properties.diskSizeGB), skuName=tostring(sku.name), diskState=tostring(properties.diskState)
| project id, name, resourceGroup, subscriptionId, location, diskSizeGB, skuName, diskState, tags
| order by diskSizeGB desc""")

    q("DeallocatedVMs", """
resources
| where type == "microsoft.compute/virtualmachines"
| where properties.extended.instanceView.powerState.displayStatus == "VM deallocated"
| extend vmSize = properties.hardwareProfile.vmSize
| project id, name, resourceGroup, subscriptionId, location, vmSize, tags
| order by name asc""")

    q("AdvisorRecommendations", """
advisorresources
| where type == "microsoft.advisor/recommendations"
| extend category=tostring(properties.category),
         impact=tostring(properties.impact),
         impactedField=tostring(properties.impactedField),
         impactedValue=tostring(properties.impactedValue),
         description=tostring(properties.shortDescription.solution)
| project id, category, impact, impactedField, impactedValue, description, subscriptionId
| order by category asc, impact desc""")

    q.close()
    save(wb, output_path)
    print("\nDiscovery complete!")
    print(f"File: {output_path}\n")
    return output_path


if __name__ == "__main__":
    run()
