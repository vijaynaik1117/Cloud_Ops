#!/bin/bash

# -------------------------------------------------------
# Script: auto_livepatch_update.sh
# Purpose: Dynamically detect and update active livepatch
# -------------------------------------------------------

LOGFILE="/var/log/livepatch_auto_update_$(date +%F_%H%M%S).log"

echo "===== Livepatch Auto Update Started: $(date) =====" | tee -a "$LOGFILE"

# Ensure root
if [ "$EUID" -ne 0 ]; then
    echo "ERROR: Run as root." | tee -a "$LOGFILE"
    exit 1
fi

# Step 1: Capture full RPM name from klp output
echo "Capturing active livepatch RPM..." | tee -a "$LOGFILE"

FULL_RPM=$(klp -v patches | awk '/RPM:/ {print $2}')

if [ -z "$FULL_RPM" ]; then
    echo "ERROR: No active livepatch RPM found." | tee -a "$LOGFILE"
    exit 1
fi

echo "Full RPM detected: $FULL_RPM" | tee -a "$LOGFILE"

# Step 2: Run zypper search with full RPM
echo "Running zypper search..." | tee -a "$LOGFILE"

SEARCH_OUTPUT=$(zypper se --details "$FULL_RPM" 2>&1)
echo "$SEARCH_OUTPUT" | tee -a "$LOGFILE"

# Step 3: Extract base package name (remove version + arch)
BASE_PACKAGE=$(echo "$SEARCH_OUTPUT" | \
    awk -F'|' '/kernel-livepatch/ {gsub(/ /,"",$2); print $2; exit}')

if [ -z "$BASE_PACKAGE" ]; then
    echo "ERROR: Could not extract base package name." | tee -a "$LOGFILE"
    exit 1
fi

echo "Base package extracted: $BASE_PACKAGE" | tee -a "$LOGFILE"

# Step 4: Update package
echo "Updating package: $BASE_PACKAGE" | tee -a "$LOGFILE"

zypper up -y "$BASE_PACKAGE" 2>&1 | tee -a "$LOGFILE"

if [ ${PIPESTATUS[0]} -eq 0 ]; then
    echo "Update completed successfully." | tee -a "$LOGFILE"
else
    echo "ERROR: Update failed." | tee -a "$LOGFILE"
    exit 1
fi

echo "===== Livepatch Auto Update Completed: $(date) =====" | tee -a "$LOGFILE"
