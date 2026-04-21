#!/usr/bin/env bash

################################
# How to Run (Do Az login first)
# $ ./hostenc.sh vm_map.json
#
# Requirements:
# - Azure CLI (az) logged in with access to listed subscriptions
# - jq installed
################################

set -euo pipefail

##########################################
# Load VM & Subscription Mapping from JSON
##########################################

VM_MAP_FILE="${1:-vm_map.json}"

if [ ! -f "$VM_MAP_FILE" ]; then
echo "ERROR: VM map file '$VM_MAP_FILE' not found!" >&2
exit 1
fi

mapfile -t VmSubMap < <(jq -r '.[] | "\(.vm):\(.subscription)"' "$VM_MAP_FILE")

##############
# Preview only
##############


###################
# Parallelism level
###################

CONCURRENCY=${CONCURRENCY:-20}  # export CONCURRENCY=10 to change

#########
# Helpers
#########

ts() { date +"%Y-%m-%d %H:%M:%S"; }
log() { echo "[$(ts)][$1][$2] $3"; }  # Level, VM, Message

run() {
if "$WHATIF"; then
log "WHATIF" "$1" "Would run: $2"
else
eval "$2"
fi
}

#########################################
# Subscription Name → ID resolution cache
#########################################

# Build associative map of subscription name -> id (and id -> id passthrough)
declare -A SUB_LOOKUP

build_sub_lookup() {
# Pull all subs visible to the current account context
# Using @tsv for robust parsing of name<tab>id lines
while IFS=$'\t' read -r sname sid; do
[[ -n "$sname" && -n "$sid" ]] || continue
SUB_LOOKUP["$sname"]="$sid"
SUB_LOOKUP["$sid"]="$sid"   # allow direct ID passthrough
done < <(az account list --all --query '[].{name:name,id:id}' -o tsv)
}

is_guid() {
[[ "$1" =~ ^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$ ]]
}

resolve_sub_id() {
local sub_input="$1"

# Fast path: if it's a GUID and present, return it
if is_guid "$sub_input"; then
echo "$sub_input"
return 0
fi

# Lookup by name (or id) in the cache
local resolved="${SUB_LOOKUP[$sub_input]:-}"
if [[ -n "$resolved" ]]; then
echo "$resolved"
return 0
fi

# As a fallback, try a live query for just this name (handles rare cache misses)
resolved="$(az account list --all --query "[?name=='${sub_input}'].id | [0]" -o tsv || true)"
if [[ -n "$resolved" ]]; then
# update cache so subsequent lookups are O(1)
SUB_LOOKUP["$sub_input"]="$resolved"
SUB_LOOKUP["$resolved"]="$resolved"
echo "$resolved"
return 0
fi

# Not found
echo ""
return 1
}

start_vm_retry() {
local sub="$1" rg="$2" vm="$3"
local attempts=0
while :; do
if run "$vm" "az vm start --subscription \"$sub\" -g \"$rg\" -n \"$vm\" --only-show-errors >/dev/null"; then
return 0
fi
attempts=$((attempts+1))
if (( attempts >= 3 )); then
log "ERROR" "$vm" "Failed to start after $attempts attempts."
return 1
fi
log "WARN" "$vm" "Retrying start in 15s (attempt $attempts)..."
sleep 15
done
}
process_vm() {
local entry="$1"
local vm="${entry%%:*}"
local sub_input="${entry##*:}"

# Resolve subscription name/ID to a concrete ID
local sub
if ! sub="$(resolve_sub_id "$sub_input")" || [[ -z "$sub" ]]; then
log "ERROR" "$vm" "Subscription '$sub_input' not found or not accessible."
return 0
fi

log "INFO" "$vm" "Processing in subscription $sub (from '$sub_input')"

##############################
# Lookup VM in Subscription ID
##############################

vm_json="$(az vm list --subscription "$sub" --query "[?name=='${vm}'] | [0]" -o json)"
if [ "$(echo "$vm_json" | jq -r '.name // empty')" = "" ]; then
log "ERROR" "$vm" "Not found in subscription $sub"
return 0
fi
rg="$(echo "$vm_json" | jq -r '.resourceGroup')"

##################
# Already Enabled?
##################
if [ "$(az vm show --subscription "$sub" -g "$rg" -n "$vm" --query "securityProfile.encryptionAtHost" -o tsv)" = "true" ]; then
log "INFO" "$vm" "Host Encryption already enabled. Skipping."
return 0
fi

#######################
# ADE Check (OS + Data)
#######################

skip_reason=""
while IFS= read -r did; do
[ -z "$did" ] && continue
if [ "$(az disk show --subscription "$sub" --ids "$did" --query "encryptionSettingsCollection.enabled" -o tsv 2>/dev/null)" = "true
" ]; then
dname=$(az disk show --subscription "$sub" --ids "$did" --query name -o tsv 2>/dev/null || echo "$did")
skip_reason="ADE enabled on disk $dname"
break
fi
  done < <(echo "$vm_json" | jq -r '[.storageProfile.osDisk.managedDisk.id, (.storageProfile.dataDisks[]?.managedDisk.id)] | map(select
(.!=null)) | .[]')

if [ -n "$skip_reason" ]; then
log "WARN" "$vm" "$skip_reason. Skipping."
return 0
  fi

########################################
# Stop/Deallocate → Set → Update → Start
########################################
log "ACTION" "$vm" "Deallocating..."
run "$vm" "az vm deallocate --subscription \"$sub\" -g \"$rg\" -n \"$vm\" --only-show-errors >/dev/null"

log "ACTION" "$vm" "Enabling EncryptionAtHost..."
run "$vm" "az vm update --subscription \"$sub\" -g \"$rg\" -n \"$vm\" --set securityProfile.encryptionAtHost=true --only-show-errors 
>/dev/null 2>&1 || az vm update --subscription \"$sub\" -g \"$rg\" -n \"$vm\" --set securityProfile.encryptionAtHost=true --only-show-e
rrors >/dev/null"

log "ACTION" "$vm" "Starting..."
if "$WHATIF"; then
    log "WHATIF" "$vm" "Would start VM"
  else
start_vm_retry "$sub" "$rg" "$vm"
fi

log "SUCCESS" "$vm" "Host Encryption enabled."
}

#####################
# Concurrency Control
#####################

main() {
build_sub_lookup

pids=()
running=0

for entry in "${VmSubMap[@]}"; do
while (( running >= CONCURRENCY )); do
wait -n || true
running=$((running-1))
done
( process_vm "$entry" ) &
pids+=($!)
running=$((running+1))
  done

for pid in "${pids[@]}"; do
wait "$pid" || true
done

echo
log "INFO" "ALL" "Completed."
}

main "$@"
