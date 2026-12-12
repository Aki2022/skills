#!/usr/bin/env python3
"""re-auth.sh から呼ぶ。ADC の type だけを出す（中身は出さない）。heredoc へ戻さないこと（adc_source.py と同じ理由）。"""
import json, sys
with open(sys.argv[1]) as f:
    print(json.load(f).get("type", ""))
