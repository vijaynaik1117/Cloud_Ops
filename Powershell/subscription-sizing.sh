#!/bin/bash

az config set extension.use_dynamic_install=yes_without_prompt

# Get the tenant name
tenant_name=$(az ad signed-in-user show --query "userPrincipalName" --output tsv | cut -d '@' -f 2)

# Prompt user to enter subscription IDs
echo "Enter the subscription IDs (space-separated):"
# read -a subscriptions
#read subscription
#subscriptions=("$subscription")
subscription=$1

if [ -z "$subscription" ]; then
    echo "Usage: $0 <subscription-id>"
    exit 1
fi

subscriptions=("$subscription")

# Get the names of the specified subscriptions
subscription_names=()
for subscription in "${subscriptions[@]}"; do
    subscription_name=$(az account show --subscription $subscription --query "name" --output tsv)
    subscription_names+=($subscription_name)
done

# Function to check if a provider is registered. Note that the script will NOT register any providers, it only performs checks for transparency.
is_provider_registered() {
    local provider=$1
    local subscription=$2
    local subscription_name=$(az account show --subscription $subscription --query "name" --output tsv)
    local status=$(az provider show --namespace $provider --query "registrationState" --output tsv 2>/dev/null)
    if [[ "$status" != "Registered" ]]; then
        echo "Provider $provider is not registered in subscription $subscription_name"
    fi
    [[ "$status" == "Registered" ]]
}

# Iterate through the specified subscriptions
for subscription in "${subscriptions[@]}"; do
    az account set --subscription $subscription

    # List VMs, including VMSS in flexible mode and count them
    if is_provider_registered "Microsoft.Compute" "$subscription"; then
        vms=$(az vm list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$vms" ]; then
            vm_count=$((vm_count + $(echo "$vms" | wc -l)))
        fi
        # Get all VMSS and filter only those in 'Uniform' mode
        vmss_list=$(az vmss list --query "[?orchestrationMode=='Uniform'].{name:name, resourceGroup:resourceGroup}" --output tsv 2>/dev/null)
        if [ -n "$vmss_list" ]; then
            while IFS=$'\t' read -r vmss_name resource_group; do
                # Count instances in each uniform VMSS
                instance_count=$(az vmss list-instances \
                    --resource-group "$resource_group" \
                    --name "$vmss_name" \
                    --query "length([])" \
                    --output tsv 2>/dev/null)
                
                if [ -n "$instance_count" ]; then
                    uniform_vmss_vm_count=$((uniform_vmss_vm_count + instance_count))
                fi
            done <<< "$vmss_list"
        fi
        # Combine both counts
        total_vm_count=$((vm_count + uniform_vmss_vm_count))
    fi

    # Count Azure SQL Database instances
    if is_provider_registered "Microsoft.Sql" "$subscription"; then
        sql_instance=$(az sql mi list --query "length(@)" --output tsv 2>/dev/null)
        if [ -n "$sql_instance" ]; then
          sql_count=$((sql_count + sql_instance))
        fi
    fi


    # Count MySQL Flexible Server instances
    if is_provider_registered "Microsoft.DBforMySQL" "$subscription"; then
        mysql=$(az mysql flexible-server list --query "length(@)" --output tsv 2>/dev/null)
        if [ -n "$mysql" ]; then
            mysql_count=$((mysql_count + mysql))
        fi
    fi

    # Count PostgreSQL instances
    if is_provider_registered "Microsoft.DBforPostgreSQL" "$subscription"; then
        postgresql=$(az postgres server list --query "length(@)" --output tsv 2>/dev/null)
        if [ -n "$postgresql" ]; then
            postgresql_count=$((postgresql_count + postgresql))
        fi
    fi

    # List Elastic resources and count them
    if is_provider_registered "Microsoft.Elastic" "$subscription"; then
        elastic_resources=$(az elastic monitor list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$elastic_resources" ]; then
            elastic_count=$((elastic_count + $(echo "$elastic_resources" | wc -l)))
        fi
    fi

    # Count Azure Synapse Analytics clusters
    if is_provider_registered "Microsoft.Synapse" "$subscription"; then
        synapse=$(az synapse workspace list --query "length(@)" --output tsv 2>/dev/null)
        if [ -n "$synapse" ]; then
            synapse_count=$((synapse_count + synapse))
        fi
    fi

    # Count Azure Cache for Redis instances
    if is_provider_registered "Microsoft.Cache" "$subscription"; then
        redis=$(az redis list --query "length(@)" --output tsv 2>/dev/null)
        if [ -n "$redis" ]; then
            redis_count=$((redis_count + redis))
        fi
    fi

    # List Cosmos DB accounts and count them
    if is_provider_registered "Microsoft.DocumentDB" "$subscription"; then
        cosmosdb_accounts=$(az cosmosdb list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$cosmosdb_accounts" ]; then
            cosmosdb_count=$((cosmosdb_count + $(echo "$cosmosdb_accounts" | wc -l)))
        fi
    fi

    # List AKS clusters and count them
    if is_provider_registered "Microsoft.ContainerService" "$subscription"; then
        aks_clusters=$(az aks list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$aks_clusters" ]; then
            aks_cluster_count=$((aks_cluster_count + $(echo "$aks_clusters" | wc -l)))
        fi
    fi

    # List AKS nodes and count them
    aks_clusters_list=$(az aks list --query "[].{name:name, resourceGroup:resourceGroup}" -o tsv)

    while IFS=$'\t' read -r cluster_name resource_group; do
        if is_provider_registered "Microsoft.ContainerService" "$subscription"; then
            nodes=$(az aks nodepool list --resource-group "$resource_group" --cluster-name "$cluster_name" --query "[].count" -o tsv 2>/dev/null)
            if [ -n "$nodes" ]; then
                aks_node_count=$((aks_node_count + $(echo "$nodes" | awk '{s+=$1} END {print s+0}')))
            fi
        fi
    done <<< "$aks_clusters_list"

    # List Container Apps and count them
    if is_provider_registered "Microsoft.App" "$subscription"; then
        container_apps=$(az containerapp list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$container_apps" ]; then
            container_app_count=$((container_app_count + $(echo "$container_apps" | wc -l)))
        fi
    fi

    # List Entra users and count them
    entra_users=$(az ad user list --query "[].userPrincipalName" --output tsv)
    for user in $entra_users; do
      entra_users_set+=("$user")
    done

    # List Azure Functions and count them
    if is_provider_registered "Microsoft.Web" "$subscription"; then
        azure_functions=$(az functionapp list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$azure_functions" ]; then
            azure_function_count=$((azure_function_count + $(echo "$azure_functions" | wc -l)))
        fi
    fi

    # List blob storage accounts and count them
    if is_provider_registered "Microsoft.Storage" "$subscription"; then
        storage_accounts=$(az storage account list --query "[?kind=='BlobStorage' || kind=='StorageV2'].name" --output tsv 2>/dev/null)
        for blob_storage in $storage_accounts; do
            # Check if the storage account has blob services enabled
            blob_endpoint=$(az storage account show --name $blob_storage --query "primaryEndpoints.blob" --output tsv 2>/dev/null)
            if [ -n "$blob_endpoint" ]; then
                blob_storage_account_count=$((blob_storage_account_count + 1))
            fi
        done
    fi

    # List Front Doors and count them
    if is_provider_registered "Microsoft.Network" "$subscription"; then
        front_doors=$(az network front-door list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$front_doors" ]; then
            front_door_count=$((front_door_count + $(echo "$front_doors" | wc -l)))
        fi
    fi

    # List API Management services and count them
    if is_provider_registered "Microsoft.ApiManagement" "$subscription"; then
        api_management=$(az apim list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$api_management" ]; then
            api_management_count=$((api_management_count + $(echo "$api_management" | wc -l)))
        fi
    fi

    # List Load Balancers and count them
    if is_provider_registered "Microsoft.Network" "$subscription"; then
        load_balancers=$(az network lb list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$load_balancers" ]; then
            load_balancer_count=$((load_balancer_count + $(echo "$load_balancers" | wc -l)))
        fi
    fi

    # List Application Gateways and count them
    if is_provider_registered "Microsoft.Network" "$subscription"; then
        application_gateways=$(az network application-gateway list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$application_gateways" ]; then
            application_gateway_count=$((application_gateway_count + $(echo "$application_gateways" | wc -l)))
        fi
    fi

    # List Cosmos DB containers and count them
    cosmosdb_accounts=$(az cosmosdb list --query "[].name" --output tsv 2>/dev/null)
    for account in $cosmosdb_accounts; do
        databases=$(az cosmosdb sql database list --account-name $account --query "[].id" --output tsv 2>/dev/null)
        for database in $databases; do
            containers=$(az cosmosdb sql container list --account-name $account --database-name $database --query "[].id" --output tsv 2>/dev/null)
            if [ -n "$containers" ]; then
                cosmosdb_container_count=$((cosmosdb_container_count + $(echo "$containers" | wc -l)))
            fi
        done
    done

    # List Cassandra tables and count them
    cosmosdb_accounts=$(az cosmosdb list --query "[].name" --output tsv 2>/dev/null)
    if [ -n "$cosmosdb_accounts" ]; then
        cosmosdb_count=$((cosmosdb_count + $(echo "$cosmosdb_accounts" | wc -l)))
        for account in $cosmosdb_accounts; do
            resource_groups=$(az cosmosdb show --name $account --query "resourceGroup" --output tsv)
            for resource_group in $resource_groups; do
                keyspaces=$(az cosmosdb cassandra keyspace list --resource-group $resource_group --account-name $account --query "[].name" --output tsv 2>/dev/null)
                for keyspace in $keyspaces; do
                    cassandra_tables=$(az cosmosdb cassandra table list --resource-group $resource_group --account-name $account --keyspace-name $keyspace --query "[].name" --output tsv 2>/dev/null)
                    if [ -n "$cassandra_tables" ]; then
                        cassandra_table_count=$((cassandra_table_count + $(echo "$cassandra_tables" | wc -l)))
                    fi
                done
            done
        done
    fi

    # List Azure Firewalls and count them
    if is_provider_registered "Microsoft.Network" "$subscription"; then
        azure_firewalls=$(az network firewall list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$azure_firewalls" ]; then
            azure_firewall_count=$((azure_firewall_count + $(echo "$azure_firewalls" | wc -l)))
        fi
    fi

    # List Azure Machine Learning Notebooks and count them
    if is_provider_registered "Microsoft.MachineLearningServices" "$subscription"; then
        ml_notebooks=$(az ml workspace list --query "[].name" --output tsv 2>/dev/null)
        if [ -n "$ml_notebooks" ]; then
            ml_notebook_count=$((ml_notebook_count + $(echo "$ml_notebooks" | wc -l)))
        fi
    fi

done

#Entra users count (global not per subscription)
total_entra_users=$(printf "%s\n" "${entra_users_set[@]}" | sort -u | wc -l)

total_compute_count=$((total_vm_count + sql_count + mysql_count + postgresql_count + elastic_count + synapse_count + total_redis_count + cosmosdb_count + aks_cluster_count + aks_node_count + container_app_count))
net_entra_users=$(( ( total_entra_users / 100 ) + ( total_entra_users % 100 > 0 ) ))
serverless_count=$((azure_function_count + blob_storage_account_count + front_door_count + api_management_count + load_balancer_count + application_gateway_count + cosmosdb_container_count + cassandra_table_count + azure_firewall_count + ml_notebook_count))
serverless_count=$((serverless_count / 20))
total_iw_count=$((net_entra_users + total_vm_count + sql_count + mysql_count + postgresql_count + elastic_count + synapse_count + total_redis_count + cosmosdb_count + aks_cluster_count + aks_node_count + container_app_count + serverless_count))

# Output the counts to a file
output_file=${OUTPUT_FILE:-resource_counts.txt}
echo "--------------------------------------------------------------------------------------"
echo "The resource counts will also be saved to the file: resource_counts.txt"
{
    echo "--------------------------------------------------------------------------------------"
    echo "Virtual Machines(Including VMSS): ${total_vm_count:-0}"
    echo "Azure SQL Managed instances: ${sql_count:-0}"
    echo "MySQL Flexible Server instances: ${mysql_count:-0}"
    echo "PostgreSQL instances: ${postgresql_count:-0}"
    echo "Elastic: ${elastic_count:-0}"
    echo "Synapse Analytics clusters: ${synapse_count:-0}"
    echo "Cache for Redis instances: ${total_redis_count:-0}"
    echo "CosmosDB Accounts: ${cosmosdb_count:-0}"
    echo "AKS Clusters: ${aks_cluster_count:-0}"
    echo "AKS Nodes: ${aks_node_count:-0}"
    echo "Container Apps: ${container_app_count:-0}"
    echo "Entra Users: ${total_entra_users:-0}"
    echo "Azure Functions: ${azure_function_count:-0}"
    echo "Blob Storage Accounts: ${blob_storage_account_count:-0}"
    echo "Front Doors: ${front_door_count:-0}"
    echo "API Management: ${api_management_count:-0}"
    echo "Load Balancers: ${load_balancer_count:-0}"
    echo "Application Gateways: ${application_gateway_count:-0}"
    echo "Cosmos DB Container: ${cosmosdb_container_count:-0}"
    echo "Cassandra Tables: ${cassandra_table_count:-0}"
    echo "Azure Firewalls: ${azure_firewall_count:-0}"
    echo "Azure Machine Learning Notebooks: ${ml_notebook_count:-0}"
    echo "--------------------------------------------------------------------------------------"
    echo "Total Compute : ${total_compute_count:-0}"
    echo "Net Entra Users: ${net_entra_users:-0}"
    echo "Total Serverless (Ratio /20 based on Darktrace licensing) : ${serverless_count:-0}"
    echo "--------------------------------------------------------------------------------------"
    echo "Total Identity Workloads (IW): ${total_iw_count:-0}"
} > "$output_file"

# Output the counts to the screen
cat "$output_file"