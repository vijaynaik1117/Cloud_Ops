az role assignment list --assignee $user --query "[?contains(scope, '/subscriptions/')].scope" -o tsv | awk -F'/' '{print $3}' | while read sub; do
  az account show --subscription $sub --query "{name:name, id:id}" -o table
done
