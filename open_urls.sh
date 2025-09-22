#!/bin/bash

# Read URLs and open them in batches to avoid "Argument list too long" error
chrome_exe="/c/Program Files/Google/Chrome/Application/chrome.exe"

# Read all URLs into an array
mapfile -t urls < urls.txt

# Open first URL in new window
"$chrome_exe" --new-window "${urls[0]}"

# Open remaining URLs as new tabs (in smaller batches)
batch_size=50
for ((i=1; i<${#urls[@]}; i+=batch_size)); do
    batch=("${urls[@]:i:batch_size}")
    "$chrome_exe" $(printf -- '--new-tab %s ' "${batch[@]}")
    sleep 1  # Small delay between batches
done