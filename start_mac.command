#!/bin/bash
cd "$(dirname "$0")"
echo "Installing required package (first time only)..."
python3 -m pip install -q -r requirements.txt
while true; do
  echo
  echo "===== NLF School Email Sender ====="
  echo "1. Send ONE test email to myself"
  echo "2. Send next 20 schools"
  echo "3. Send to ALL remaining schools"
  echo "4. Retry failed schools"
  echo "5. Exit"
  read -p "Choose 1-5: " c
  case $c in
    1) read -p "Your email address: " em; python3 send_emails.py --test-to "$em";;
    2) python3 send_emails.py --limit 20;;
    3) python3 send_emails.py;;
    4) python3 send_emails.py --retry-failed;;
    5) exit 0;;
  esac
done
