#!/bin/bash

# Stop if a required command fails
set -e

# Move to the directory containing this script
cd "$(dirname "$0")"

# Activate the project's virtual environment
source .ytagent/bin/activate

# Make videos for every presentation in input_ppt/ and upload them to YouTube
python ppt_youtube_agent.py --process-next --upload
