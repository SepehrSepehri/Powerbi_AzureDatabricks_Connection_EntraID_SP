import msal
import requests
import os
from dotenv import load_dotenv
load_dotenv()


tenant_id = os.getenv("TENANT_ID")
principal_id = os.getenv("PRINCIPAL_ID")

# Entra ID Managed service principal for PowerBi-Databricks connection Creator
client_id = os.getenv("CLIENT_ID")
client_secret = os.getenv("CLIENT_SECRET")
client_adb_secret = os.getenv("CLIENT_ADB_SECRET")

# Entra ID Managed service principal for PowerBi-Databricks connection User
client_id2 = os.getenv("CLIENT_ID2")
client_secret2 = os.getenv("CLIENT_SECRET2")
client_adb_secret2 = os.getenv("CLIENT_ADB_SECRET2")



authority = f"https://login.microsoftonline.com/{tenant_id}"
base_url = "https://api.fabric.microsoft.com/v1/"

# Scopes for Fabric APIs (client credentials flow requires /.default)
scopes = [
    "https://api.fabric.microsoft.com/.default"
]


def get_authentication_app():
    """
    Function to create and return a MSAL ConfidentialClientApplication instance.
    This is used for acquiring tokens using client credentials flow.
    """
    return msal.ConfidentialClientApplication(
        client_id=client_id,
        client_credential=client_secret,
        authority=authority
    )


def get_access_token():
    """
    Function to acquire an access token using client credentials flow.
    Returns the access token if successful, otherwise returns None.
    """
    result = get_authentication_app().acquire_token_for_client(scopes=scopes)
    if "access_token" in result:
        return result["access_token"]
    else:
        print(f"Error: {result.get('error_description', 'No token acquired')}")
        return None
    



def create_connection(connection_name):
    """
    Function to create a cloud connector.
    Returns the response text if successful, otherwise returns None.
    """
    token = get_access_token()
    if token:
        print(f"Creating Connection {connection_name} ...")
        client = requests.Session()
        client.headers.update({"Authorization": f"Bearer {token}"})
        url = f"{base_url}connections"
            
        payload = {
                "connectivityType": "ShareableCloud", # ShareableCloud, VirtualNetworkGateway, OnPremisesGateway
                "displayName": f"{connection_name}",
                "allowConnectionUsageInGateway" : True,
                "connectionDetails": {
                                        "type": "Databricks",
                                        "creationMethod": "Databricks.Catalogs",
                                        "parameters": [
                                                        {"name": "host", 
                                                        "dataType": "Text", 
                                                        "value": ""}, # add SQL Warehouse Hostname from your Databricks workspace
                                                        {"name": "httpPath", 
                                                        "dataType": "Text", 
                                                        "value": ""}, # add SQL Warehouse HTTP Path from your Databricks workspace
                                                        {"name": "Catalog",
                                                        "dataType": "Text",
                                                        "value": ""}, # add Catalog from your Databricks workspace
                                                        {"name": 'Database',
                                                        "dataType": "Text", 
                                                        "value": ""} # add Database from your Databricks workspace
                                        ]
                },
                "privacyLevel": "Organizational",
                "credentialDetails": {
                                        "singleSignOnType": "None",
                                        "connectionEncryption": "NotEncrypted",
                                        "skipTestConnection": False,
                                        "credentials": {
                                                        "credentialType": "ServicePrincipal",
                                                        "servicePrincipalClientId": f"{client_id2}",
                                                        "servicePrincipalSecret": f"{client_secret2}",
                                                        "tenantId" : f"{tenant_id}"
                                        }
                }
        }
        response = client.post(url, json=payload)
        if response.ok:
            print(f"{connection_name} Connection created...")
            return response.json()
        else:
            print(f"Error: {response.status_code} - {response.reason}\n\n\n")
            print(f"Error: {response.content}\n\n")
            print(f"Error: {response.raw}\n\n")
            return None
    return None


# the following functions can be used to automate the binding of semantic model to connection - these steps can be down via GUI
def take_ownership_semantic_model(workspace_id,semantic_model_id):
    """
    Function to take ownership of a semantic model.
    """
    token = get_access_token()
    if token:
        print("Taking over the ownership of the semantic model...")
        client = requests.Session()
        client.headers.update({"Authorization": f"Bearer {token}"})
        url = f"https://api.powerbi.com/v1.0/myorg/groups/{workspace_id}/datasets/{semantic_model_id}/Default.TakeOver"
        response = client.post(url)
        if response.ok:
            print("The ownership of the semantic model has been taken.")
        else:
            print(f"Error: {response.status_code} - {response.reason}\n\n\n")
            print(f"Error: {response.content}\n\n")
            print(f"Error: {response.raw}\n\n")
            return None
    return None


def bind_semantic_model_connection(semantic_model_id, workspace_id,connection_id):
    """
    Function to bind a semantic model to a workspace.
    """
    token = get_access_token()
    if token:
        print("Binding Semantic Model to Connection...")
        client = requests.Session()
        client.headers.update({"Authorization": f"Bearer {token}"})
        url = f"{base_url}workspaces/{workspace_id}/semanticModels/{semantic_model_id}/bindConnection"
        payload = {
                    "connectionBinding": {
                        f"id": f"{connection_id}",
                        "connectivityType": "ShareableCloud", # ShareableCloud, VirtualNetworkGateway
                        "connectionDetails": {
                        "type": "Databricks",
                        "path": '{"host":"adb-739048271378047.7.azuredatabricks.net","httpPath":"\\/sql\\/1.0\\/warehouses\\/10eb8eab126cedd2"}'
                        }
                    }
        }
        response = client.post(url, json=payload)
        if response.ok:
            print("Semantic Model has been bound to the Connection...")
            # return response.json()
        else:
            print(f"Error: {response.status_code} - {response.reason}\n\n\n")
            print(f"Error: {response.content}\n\n")
            print(f"Error: {response.raw}\n\n")
            return None
    return None


# this function can be used to add role assignment to the connection so that User in PowerBI Service can use, shared, and managed the connection
def add_connection_role_assignment(connection_id, principal_id):
    """
    Function to add role assignment to a connection.
    """
    token = get_access_token()
    if token:
        client = requests.Session()
        client.headers.update({"Authorization": f"Bearer {token}"})
        url = f"{base_url}connections/{connection_id}/roleAssignments"
        payload = {
                    "principal": {
                        "id": f"{principal_id}",
                        "type": "User", # "ServicePrincipal" or "Group", etc
                        "UserDetails" : {
                                        "userPrincipalName": "" # add the user principal name of the user 
                        }
                    },
                    "role": "Owner" # other roles can be "User" and "UserWithReshare", "Owner"
                    }
        response = client.post(url, json=payload)
        if response.ok:
            return response.json()
        else:
            print(f"Error: {response.status_code} - {response.reason}\n\n\n")
            print(f"Error: {response.content}\n\n")
            print(f"Error: {response.raw}\n\n")
            return None
    return None



if __name__ == "__main__":

    # Create Connection:
    connection_name = "" # add your desired connection name
    connection = create_connection(connection_name)
    print("connection ID: ",connection['id'])
    connection_id = connection["id"]
    
    # the following steps can be done via GUI - included here for automation purposes:

    semantic_model_id =  "" # can be found in the URL of the semantic model in PowerBI Service 
    workspace_id = "" # can be found in the URL of the workspace in PowerBI Service

    # Take Ownership of Semantic Model
    semantic_model_ownership = take_ownership_semantic_model(workspace_id,semantic_model_id)

    # Bind Semantic Model to Connection
    binding = bind_semantic_model_connection(semantic_model_id, workspace_id,connection_id)

    
    # print("Adding Role Assignment to Connection to PowerBI Service User...")
    add_connection_role_assignment(connection_id, principal_id)
