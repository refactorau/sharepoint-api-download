#!/bin/bash

# SharePoint Site Downloader - Simple run script
# Make sure to fill in your .env file first!

set -e

# Check if .env exists
if [ ! -f .env ]; then
    echo "Error: .env file not found!"
    echo "Please copy env.example to .env and fill in your values:"
    echo "  cp env.example .env"
    echo "  # Edit .env with your TENANT_ID, CLIENT_ID, CLIENT_SECRET, SITE_URL"
    exit 1
fi

# Load environment variables
export $(cat .env | grep -v '^#' | xargs)

# Check required variables
if [ -z "$TENANT_ID" ] || [ -z "$CLIENT_ID" ] || [ -z "$SITE_URL" ]; then
    echo "Error: Missing required environment variables!"
    echo "Please set TENANT_ID, CLIENT_ID, and SITE_URL in your .env file"
    exit 1
fi

# Set defaults
AUTH_FLOW=${AUTH_FLOW:-application}
OUTPUT_DIR=${OUTPUT_DIR:-./downloads}
CONCURRENCY=${CONCURRENCY:-4}
GENERATE_STATIC=${GENERATE_STATIC:-false}

echo "Downloading SharePoint site: $SITE_URL"
echo "Output directory: $OUTPUT_DIR"
echo "Auth flow: $AUTH_FLOW"
if [ "$GENERATE_STATIC" = "true" ]; then
    echo "Static site generation: enabled"
fi
echo ""

# Run the downloader
if [ "$AUTH_FLOW" = "application" ]; then
    if [ -z "$CLIENT_SECRET" ]; then
        echo "Error: CLIENT_SECRET required for application auth flow"
        exit 1
    fi
    ./.venv/bin/python -m sharepoint_downloader.cli \
        --site-url "$SITE_URL" \
        --output "$OUTPUT_DIR" \
        --auth application \
        --tenant-id "$TENANT_ID" \
        --client-id "$CLIENT_ID" \
        --client-secret "$CLIENT_SECRET" \
        --concurrency "$CONCURRENCY" \
        --skip-existing \
        $([ "$GENERATE_STATIC" = "true" ] && echo "--generate-static")
else
    ./.venv/bin/python -m sharepoint_downloader.cli \
        --site-url "$SITE_URL" \
        --output "$OUTPUT_DIR" \
        --auth device \
        --tenant-id "$TENANT_ID" \
        --client-id "$CLIENT_ID" \
        --concurrency "$CONCURRENCY" \
        --skip-existing \
        $([ "$GENERATE_STATIC" = "true" ] && echo "--generate-static")
fi

echo ""
echo "Download completed! Check $OUTPUT_DIR for your files."
