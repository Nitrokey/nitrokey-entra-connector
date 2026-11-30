import argparse
import sys
import traceback

import requests
from azure.identity import AzureAuthorityHosts, InteractiveBrowserCredential

AUTHORITY = AzureAuthorityHosts.AZURE_PUBLIC_CLOUD
GRAPH = "https://graph.microsoft.com"

SCOPES = ["User.Read.All", "Organization.Read.All", "Application.ReadWrite.All"]


def cleanup(tenant_id):
    """
    This function removes the Azure AD applications for the sample. These applications were created by the Configure.ps1 script
    """
    # Connect to the Microsoft Graph API
    print("Connecting to Microsoft Graph")

    credential = InteractiveBrowserCredential(
        tenant_id=tenant_id or "organizations", authority=AUTHORITY
    )
    token = credential.get_token(*[f"{GRAPH}/{s}" for s in SCOPES]).token
    session = requests.Session()
    session.headers["Authorization"] = f"Bearer {token}"
    base = f"{GRAPH}/v1.0"

    def get(path, **params):
        r = session.get(f"{base}{path}", params=params)
        r.raise_for_status()
        return r.json()["value"]

    def delete(path):
        r = session.delete(f"{base}{path}")
        r.raise_for_status()

    # Get the user running the script
    current_user_principal_name = session.get(f"{base}/me").json()["userPrincipalName"]
    user = get("/users", **{"$filter": f"userPrincipalName eq '{current_user_principal_name}'"})

    # get the tenant we signed in to
    tenant = get("/organization")[0]
    tenant_name = tenant["displayName"]

    verified_domain = next(d for d in tenant["verifiedDomains"] if d.get("isDefault") is True)
    verified_domain_name = verified_domain["name"]
    tenant_id = tenant["id"]

    print(
        "Connected to Tenant {0} ({1}) as account '{2}'. Domain is '{3}'".format(
            tenant["displayName"], tenant["id"], current_user_principal_name, verified_domain_name
        )
    )

    # Removes the applications
    print(f"Cleaning-up applications from tenant '{tenant_id}'")

    print("Removing 'webApp' (WebApp-RolesClaims) if needed")
    try:
        for app in get("/applications", **{"$filter": "displayName eq 'WebApp-RolesClaims'"}):
            delete(f"/applications/{app['id']}")
    except Exception as e:
        message = e
        print(f"⚠ {e}")
        print(f"✘ Unable to remove the application 'WebApp-RolesClaims'. Error is {message}. Try deleting manually.")

    print("Making sure there are no more (WebApp-RolesClaims) applications found, will remove if needed...")
    apps = get("/applications", **{"$filter": "displayName eq 'WebApp-RolesClaims'"})

    for app in apps:
        delete(f"/applications/{app['id']}")
        print("Removed WebApp-RolesClaims..")

    # also remove service principals of this app
    try:
        for sp in get("/servicePrincipals", **{"$filter": "displayName eq 'WebApp-RolesClaims'"}):
            delete(f"/servicePrincipals/{sp['id']}")
    except Exception as e:
        message = e
        print(f"⚠ {e}")
        print(f"✘ Unable to remove ServicePrincipal 'WebApp-RolesClaims'. Error is {message}. Try deleting manually from Enterprise applications.")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--tenantId",
        help='Tenant ID (This is a GUID which represents the "Directory ID" of the AzureAD tenant into which you want to create the apps',
    )
    args = parser.parse_args()

    try:
        cleanup(args.tenantId)
    except Exception as e:
        traceback.print_exc()
        message = e
        print(f"⚠ {e}")
        print(f"✘ Unable to register apps. Error is {message}.")

    print("Disconnecting from tenant")


if __name__ == "__main__":
    main()