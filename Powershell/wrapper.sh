#!/bin/bash

INPUT_FILE="subscription.txt"

if [ ! -f "$INPUT_FILE" ]; then
    echo "subscription.txt not found!"
    exit 1
fi

echo "Starting execution for all subscriptions..."

counter=1

while IFS= read -r subscription || [ -n "$subscription" ]; do

    [ -z "$subscription" ] && continue

    OUTPUT_FILE="resource_counts_${counter}.txt"

    echo "--------------------------------------------------"
    echo "Processing Subscription: $subscription"
    echo "Saving Output To: $OUTPUT_FILE"
    echo "--------------------------------------------------"

    # ✅ PASS ARGUMENT (correct way)
    OUTPUT_FILE="$OUTPUT_FILE" ./subscription-sizing.sh "$subscription"

    echo "Completed: $subscription"
    echo ""

    ((counter++))

done < "$INPUT_FILE"

echo "--------------------------------------------------"
echo "All subscriptions processed."