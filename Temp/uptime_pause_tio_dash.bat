@echo off
curl -s -X POST "https://api.uptimerobot.com/v2/editMonitor" -H "Content-Type: application/x-www-form-urlencoded" -d "api_key=%UPTIMEROBOT_API_KEY%&id=802787313&status=0"
