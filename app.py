import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import csv
import inspect
import io
import html
import numbers
import re
import hashlib
import calendar
import urllib.request
import urllib.error
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone

# Máy chủ (Streamlit Cloud) chạy giờ UTC -> luôn dùng giờ Việt Nam cho mọi mốc thời gian / "hôm nay".
try:
    from zoneinfo import ZoneInfo
    LOCAL_TZ = ZoneInfo("Asia/Ho_Chi_Minh")
except Exception:                                   # thiếu tzdata -> UTC+7 cố định (VN không có giờ mùa hè)
    LOCAL_TZ = timezone(timedelta(hours=7))


def now_local() -> datetime:
    return datetime.now(LOCAL_TZ)


def today_local() -> date:
    return now_local().date()

from openpyxl.styles import PatternFill, Font, Alignment

# Logo công ty SONGWOL (SVG vector, nhúng sẵn để chỉ cần 1 file app.py) + biểu tượng tab trình duyệt.
LOGO_SVG_B64 = "PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHhtbG5zOnhsaW5rPSJodHRwOi8vd3d3LnczLm9yZy8xOTk5L3hsaW5rIiB2aWV3Qm94PSIxMy45OCA2NC4zNiAxMTY0Ljc2IDI4NC40NCI+CjxwYXRoIGZpbGwtcnVsZT0ibm9uemVybyIgZmlsbD0icmdiKDU0LjY0NzgyNyUsIDguMzY3OTIlLCAyMC42NzcxODUlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDMzMC4xMTMyODEgNjYuMDE1NjI1IEwgMzA5LjMzOTg0NCA2Ni4wMTU2MjUgTCA0OS4xNzU3ODEgNjUuNzc3MzQ0IEMgMzIuMDMxMjUgNjUuNzc3MzQ0IDE2Ljg1MTU2MiA4MS42Njc5NjkgMTYuODUxNTYyIDk4LjA0Njg3NSBMIDE2LjQ5NjA5NCAyMDUuNzI2NTYyIEwgMTYuODM5ODQ0IDMwOS45ODgyODEgTCAxNi44Mzk4NDQgMzQ2LjY0ODQzOCBMIDMwNS4zNDM3NSAzNDYuNjQ4NDM4IEwgMzA1LjM0Mzc1IDMxMy4zNDc2NTYgTCAzMDUuNDI1NzgxIDMxMy4zMzk4NDQgTCAzMDUuMDc0MjE5IDIwNS43MjY1NjIgTCAzMDUuNDI1NzgxIDk4LjA0Njg3NSBDIDMwNS40MjU3ODEgODQuMTYwMTU2IDMxNi4zNTE1NjIgNzAuNjY0MDYyIDMzMC4xMTcxODggNjYuODY3MTg4IFogTSAzMzAuMTEzMjgxIDY2LjAxNTYyNSAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoMTAwJSwgMTAwJSwgMTAwJSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSAyNzcuNzAzMTI1IDIwMS43OTY4NzUgTCAyNjkuNDg4MjgxIDIwMS43OTY4NzUgQyAyNjguMDg5ODQ0IDIwMS43OTY4NzUgMjY2Ljk1NzAzMSAyMDIuOTUzMTI1IDI2Ni45NTcwMzEgMjA0LjM1MTU2MiBMIDI2Ni45NTcwMzEgMjQ1LjA4NTkzOCBMIDI2Ni4xNjQwNjIgMjQ1LjUwNzgxMiBDIDI1My43NDIxODggMjUyLjIyNjU2MiAyMjYuODUxNTYyIDI1Mi45MTc5NjkgMjI2LjU4NTkzOCAyNTIuOTE3OTY5IEwgMTc3Ljc1IDI1Mi45MTc5NjkgQyAxNzYuMzYzMjgxIDI1Mi45MTc5NjkgMTc1LjIzMDQ2OSAyNTQuMDUwNzgxIDE3NS4yMzA0NjkgMjU1LjQ1MzEyNSBMIDE3NS4yMzA0NjkgMjU2LjAyNzM0NCBDIDE3NS4yMzA0NjkgMjU3LjQ0MTQwNiAxNzYuMzYzMjgxIDI1OC41NjI1IDE3Ny43NSAyNTguNTYyNSBMIDIxMC4wMjczNDQgMjU4LjU2MjUgTCAyMTAuMDI3MzQ0IDI2NC45MTQwNjIgQyAyMTAuMDI3MzQ0IDI2Ni4zMjgxMjUgMjExLjE2MDE1NiAyNjcuNDU3MDMxIDIxMi41NjY0MDYgMjY3LjQ1NzAzMSBMIDIyMC43NzM0MzggMjY3LjQ1NzAzMSBDIDIyMi4xNzE4NzUgMjY3LjQ1NzAzMSAyMjMuMzI0MjE5IDI2Ni4zMjgxMjUgMjIzLjMyNDIxOSAyNjQuOTE0MDYyIEwgMjIzLjMyNDIxOSAyNTguNTYyNSBMIDIyNi41ODU5MzggMjU4LjU2MjUgQyAyNDQuMjY1NjI1IDI1OC4yNjU2MjUgMjYyLjg1NTQ2OSAyNTEuMDgyMDMxIDI2NC45MTAxNTYgMjUwLjI3NzM0NCBMIDI2Ni45NTcwMzEgMjQ5LjQ2ODc1IEwgMjY2Ljk1NzAzMSAyNjEuODc4OTA2IEwgMjUyLjIyNjU2MiAyNjEuODc4OTA2IEMgMjUwLjgwODU5NCAyNjEuODc4OTA2IDI0OS42NzU3ODEgMjYzLjAyNzM0NCAyNDkuNjc1NzgxIDI2NC40MTc5NjkgTCAyNDkuNjc1NzgxIDI2NC45ODgyODEgQyAyNDkuNjc1NzgxIDI2Ni40MDYyNSAyNTAuODA4NTk0IDI2Ny41NDI5NjkgMjUyLjIyNjU2MiAyNjcuNTQyOTY5IEwgMjc3LjcwMzEyNSAyNjcuNTQyOTY5IEMgMjc5LjEwMTU2MiAyNjcuNTQyOTY5IDI4MC4yNjk1MzEgMjY2LjQwNjI1IDI4MC4yNjk1MzEgMjY0Ljk4ODI4MSBMIDI4MC4yNjk1MzEgMjA0LjM1MTU2MiBDIDI4MC4yNjk1MzEgMjAyLjk1MzEyNSAyNzkuMTAxNTYyIDIwMS43OTY4NzUgMjc3LjcwMzEyNSAyMDEuNzk2ODc1ICIvPgo8cGF0aCBmaWxsLXJ1bGU9Im5vbnplcm8iIGZpbGw9InJnYigxMDAlLCAxMDAlLCAxMDAlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDI3Ny43MDMxMjUgMjc0Ljk0NTMxMiBMIDE4Ny41MDc4MTIgMjc0Ljk0NTMxMiBDIDE4Ni4xMDU0NjkgMjc0Ljk0NTMxMiAxODQuOTYwOTM4IDI3Ni4xMDE1NjIgMTg0Ljk2MDkzOCAyNzcuNTA3ODEyIEwgMTg0Ljk2MDkzOCAyNzguMDY2NDA2IEMgMTg0Ljk2MDkzOCAyNzkuNDY4NzUgMTg2LjEwNTQ2OSAyODAuNjI1IDE4Ny41MDc4MTIgMjgwLjYyNSBMIDI2Ni45NTcwMzEgMjgwLjYyNSBMIDI2Ni45NTcwMzEgMjkyLjY0MDYyNSBMIDE4Ny41MDc4MTIgMjkyLjY0MDYyNSBDIDE4Ni4xMDU0NjkgMjkyLjY0MDYyNSAxODQuOTYwOTM4IDI5My44NTU0NjkgMTg0Ljk2MDkzOCAyOTUuMzM5ODQ0IEwgMTg0Ljk2MDkzOCAzMDIuMzE2NDA2IEMgMTg0Ljk2MDkzOCAzMDUuNTE5NTMxIDE4Ni4xOTE0MDYgMzE2LjAyMzQzOCAyMDIuMzIwMzEyIDMxNi4wMjM0MzggTCAyNzcuNzAzMTI1IDMxNi4wMjM0MzggQyAyNzkuMTAxNTYyIDMxNi4wMjM0MzggMjgwLjI2OTUzMSAzMTQuODgyODEyIDI4MC4yNjk1MzEgMzEzLjQ2NDg0NCBMIDI4MC4yNjk1MzEgMzEyLjg5NDUzMSBDIDI4MC4yNjk1MzEgMzExLjUgMjc5LjEwMTU2MiAzMTAuMzY3MTg4IDI3Ny43MDMxMjUgMzEwLjM2NzE4OCBMIDIwOC40MjE4NzUgMzEwLjM2NzE4OCBDIDE5OS4yNTM5MDYgMzEwLjM2NzE4OCAxOTguMjM0Mzc1IDMwNC43MjI2NTYgMTk4LjIzNDM3NSAzMDIuMzE2NDA2IEwgMTk4LjIzNDM3NSAyOTguMzI0MjE5IEwgMjc3LjcwMzEyNSAyOTguMzI0MjE5IEMgMjc5LjEwMTU2MiAyOTguMzI0MjE5IDI4MC4yNjk1MzEgMjk3LjExMzI4MSAyODAuMjY5NTMxIDI5NS42MjUgTCAyODAuMjY5NTMxIDI3Ny42NDg0MzggQyAyODAuMjY5NTMxIDI3Ni4xNjQwNjIgMjc5LjEwMTU2MiAyNzQuOTQ1MzEyIDI3Ny43MDMxMjUgMjc0Ljk0NTMxMiAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoMTAwJSwgMTAwJSwgMTAwJSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSAyMTcuMTc5Njg4IDIxMC4yMzgyODEgQyAyMzAuNjEzMjgxIDIxMC4yMzgyODEgMjQxLjEzMjgxMiAyMTYuNjk5MjE5IDI0MS4xMzI4MTIgMjI0LjkxNzk2OSBDIDI0MS4xMzI4MTIgMjMzLjE3NTc4MSAyMzAuNjEzMjgxIDIzOS42Mjg5MDYgMjE3LjE3OTY4OCAyMzkuNjI4OTA2IEMgMjAzLjc1IDIzOS42Mjg5MDYgMTkzLjI0NjA5NCAyMzMuMTc1NzgxIDE5My4yNDYwOTQgMjI0LjkxNzk2OSBDIDE5My4yNDYwOTQgMjE2LjY5OTIxOSAyMDMuNzUgMjEwLjIzODI4MSAyMTcuMTc5Njg4IDIxMC4yMzgyODEgTSAyMTcuMTc5Njg4IDI0NS4zMDA3ODEgQyAyMzcuODE2NDA2IDI0NS4zMDA3ODEgMjU0LjU3ODEyNSAyMzYuMTQ4NDM4IDI1NC41NzgxMjUgMjI0LjkxNzk2OSBDIDI1NC41NzgxMjUgMjEzLjcwMzEyNSAyMzcuODE2NDA2IDIwNC41NTQ2ODggMjE3LjE3OTY4OCAyMDQuNTU0Njg4IEMgMTk2LjU3MDMxMiAyMDQuNTU0Njg4IDE3OS43OTI5NjkgMjEzLjcwMzEyNSAxNzkuNzkyOTY5IDIyNC45MTc5NjkgQyAxNzkuNzkyOTY5IDIzNi4xNDg0MzggMTk2LjU3MDMxMiAyNDUuMzAwNzgxIDIxNy4xNzk2ODggMjQ1LjMwMDc4MSAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoMTAwJSwgMTAwJSwgMTAwJSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSAxNTIuNzQyMTg4IDI1Ny40MDYyNSBMIDEwNC4zNzUgMjU3LjQwNjI1IEwgMTA0LjM3NSAyNDMuOTEwMTU2IEMgMTA0LjM3NSAyNDIuNDYwOTM4IDEwMy4yMTQ4NDQgMjQxLjI2OTUzMSAxMDEuNzYxNzE5IDI0MS4yNjk1MzEgTCA5My4zNzUgMjQxLjI2OTUzMSBDIDkxLjkyMTg3NSAyNDEuMjY5NTMxIDkwLjc2MTcxOSAyNDIuNDYwOTM4IDkwLjc2MTcxOSAyNDMuOTEwMTU2IEwgOTAuNzYxNzE5IDI1Ny40MDYyNSBMIDQyLjQwNjI1IDI1Ny40MDYyNSBDIDQwLjk1MzEyNSAyNTcuNDA2MjUgMzkuNzkyOTY5IDI1OC41NzgxMjUgMzkuNzkyOTY5IDI2MC4wMTk1MzEgTCAzOS43OTI5NjkgMjYwLjU4OTg0NCBDIDM5Ljc5Mjk2OSAyNjIuMDMxMjUgNDAuOTUzMTI1IDI2My4yMDcwMzEgNDIuNDA2MjUgMjYzLjIwNzAzMSBMIDE1Mi43NDIxODggMjYzLjIwNzAzMSBDIDE1NC4xOTE0MDYgMjYzLjIwNzAzMSAxNTUuMzU1NDY5IDI2Mi4wMzEyNSAxNTUuMzU1NDY5IDI2MC41ODk4NDQgTCAxNTUuMzU1NDY5IDI2MC4wMTk1MzEgQyAxNTUuMzU1NDY5IDI1OC41NzgxMjUgMTU0LjE5MTQwNiAyNTcuNDA2MjUgMTUyLjc0MjE4OCAyNTcuNDA2MjUgIi8+CjxwYXRoIGZpbGwtcnVsZT0ibm9uemVybyIgZmlsbD0icmdiKDEwMCUsIDEwMCUsIDEwMCUpIiBmaWxsLW9wYWNpdHk9IjEiIGQ9Ik0gMTMxLjE2NDA2MiAyOTMuNTk3NjU2IEMgMTMxLjE2NDA2MiAzMDMuMDExNzE5IDExNi40MTAxNTYgMzEwLjM5NDUzMSA5Ny41NTQ2ODggMzEwLjM5NDUzMSBDIDc4LjczNDM3NSAzMTAuMzk0NTMxIDYzLjk3NjU2MiAzMDMuMDExNzE5IDYzLjk3NjU2MiAyOTMuNTk3NjU2IEMgNjMuOTc2NTYyIDI4NC4xODc1IDc4LjczNDM3NSAyNzYuODEyNSA5Ny41NTQ2ODggMjc2LjgxMjUgQyAxMTYuNDEwMTU2IDI3Ni44MTI1IDEzMS4xNjQwNjIgMjg0LjE4NzUgMTMxLjE2NDA2MiAyOTMuNTk3NjU2IE0gNTAuMzE2NDA2IDI5My41OTc2NTYgQyA1MC4zMTY0MDYgMzA2LjA5NzY1NiA3MS41MzEyNSAzMTYuMjczNDM4IDk3LjU1NDY4OCAzMTYuMjczNDM4IEMgMTIzLjYzMjgxMiAzMTYuMjczNDM4IDE0NC44MjAzMTIgMzA2LjA5NzY1NiAxNDQuODIwMzEyIDI5My41OTc2NTYgQyAxNDQuODIwMzEyIDI4MS4wODIwMzEgMTIzLjYzMjgxMiAyNzAuOTI1NzgxIDk3LjU1NDY4OCAyNzAuOTI1NzgxIEMgNzEuNTMxMjUgMjcwLjkyNTc4MSA1MC4zMTY0MDYgMjgxLjA4MjAzMSA1MC4zMTY0MDYgMjkzLjU5NzY1NiAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoMTAwJSwgMTAwJSwgMTAwJSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSA2Mi4zODY3MTkgMjQ0LjQ4MDQ2OSBDIDYzLjkxNzk2OSAyNDIuMzIwMzEyIDcxLjk2ODc1IDIzMS4xNDQ1MzEgNzkuMTEzMjgxIDIyMS4yMjY1NjIgTCA3OS41ODIwMzEgMjIwLjU3MDMxMiBMIDgwLjQwMjM0NCAyMjAuNjA5Mzc1IEMgMTI3LjQ0MTQwNiAyMjEuOTQ1MzEyIDEzNC42MTcxODggMjQwLjcwNzAzMSAxMzUuNTc4MTI1IDI0NC40NTMxMjUgQyAxMzYuMTIxMDk0IDI0Ni41MjczNDQgMTM3LjEwOTM3NSAyNDcuNjU2MjUgMTM4LjQyOTY4OCAyNDcuNjU2MjUgTCAxMzguNjI1IDI0Ny42NDQ1MzEgTCAxNDguODA4NTk0IDI0Ny42MjEwOTQgQyAxNDkuNDM3NSAyNDcuNjIxMDk0IDE0OS41NzAzMTIgMjQ3LjQxNDA2MiAxNDkuNjEzMjgxIDI0Ny4zMzk4NDQgQyAxNTAuMDc4MTI1IDI0Ni42NTYyNSAxNDkuNjc5Njg4IDI0NC42MDU0NjkgMTQ5LjIwNzAzMSAyNDMuNDQ5MjE5IEMgMTM4Ljg4NjcxOSAyMTYuMjIyNjU2IDkxLjk1NzAzMSAyMTQuOTM3NSA4Ni42NDQ1MzEgMjE0Ljg4MjgxMiBMIDgzLjY5OTIxOSAyMTQuODYzMjgxIEwgOTAuODc4OTA2IDIwNC45MjU3ODEgQyA5Mi4yNTc4MTIgMjAzLjEyODkwNiA5Mi4xOTkyMTkgMjAyLjQ1MzEyNSA5Mi4xOTUzMTIgMjAyLjQxMDE1NiBDIDkyLjE5NTMxMiAyMDIuNDEwMTU2IDkxLjgzNTkzOCAyMDIuMTI4OTA2IDkwLjU1NDY4OCAyMDIuMTI4OTA2IEwgODMuNzUzOTA2IDIwMi4xMjg5MDYgQyA4Mi42MjUgMjAyLjEyODkwNiA3OS42MDE1NjIgMjAyLjEyODkwNiA3NS4zMzU5MzggMjA2LjM2MzI4MSBDIDY1Ljc5Njg3NSAyMTkuMDE5NTMxIDQ3LjI5Mjk2OSAyNDMuNDI5Njg4IDQ2LjgwMDc4MSAyNDQuMTUyMzQ0IEMgNDUuMTU2MjUgMjQ2LjM2NzE4OCA0NS4zMDg1OTQgMjQ2Ljk1MzEyNSA0NS4zNDM3NSAyNDcuMDU4NTk0IEMgNDUuNDA2MjUgMjQ3LjE3OTY4OCA0NS44MjQyMTkgMjQ3LjUwMzkwNiA0Ny4xMjEwOTQgMjQ3LjYyMTA5NCBMIDU3LjIzODI4MSAyNDcuNjIxMDk0IEMgNTguMjEwOTM4IDI0Ny42MjEwOTQgNjAuMTY0MDYyIDI0Ny42MjEwOTQgNjIuMzg2NzE5IDI0NC40ODA0NjkgIi8+CjxwYXRoIGZpbGwtcnVsZT0ibm9uemVybyIgZmlsbD0icmdiKDU1LjY4Njk1MSUsIDguMjM1MTY4JSwgMjIuMzUyNiUpIiBmaWxsLW9wYWNpdHk9IjEiIGQ9Ik0gMzQ2LjM5ODQzOCAzMTcuMjg1MTU2IEwgMzQ2LjM5ODQzOCAzMTEuNDE0MDYyIEMgMzU3LjMwNDY4OCAzMTIuNTg1OTM4IDM2OS4wNTQ2ODggMzEzLjU5NzY1NiAzODEuOTc2NTYyIDMxMy41OTc2NTYgQyA0MDYuNDc2NTYyIDMxMy41OTc2NTYgNDE5LjkwMjM0NCAzMDYuNTQ2ODc1IDQxOS45MDIzNDQgMjg5LjU5Mzc1IEMgNDE5LjkwMjM0NCAyODEuODc1IDQxNy43MjI2NTYgMjc3LjE3NTc4MSA0MTIuNTE5NTMxIDI3My42NTIzNDQgQyA0MDcuNDg0Mzc1IDI2OS43OTI5NjkgMzk5LjA5Mzc1IDI2Ny42MDkzNzUgMzg2LjY3NTc4MSAyNjMuNzUgQyAzNzQuNDI1NzgxIDI2MC4yMjY1NjIgMzY0LjY4NzUgMjU2Ljg3MTA5NCAzNTguMTQ0NTMxIDI1MS44MzU5MzggQyAzNTEuNDI5Njg4IDI0Ni42MzI4MTIgMzQ3LjkwNjI1IDIzOS40MTc5NjkgMzQ3LjkwNjI1IDIyOC42NzU3ODEgQyAzNDcuOTA2MjUgMjAyLjMyODEyNSAzNjkuMjIyNjU2IDE5NC43NzczNDQgMzk2LjA3NDIxOSAxOTQuNzc3MzQ0IEMgNDA0LjQ2NDg0NCAxOTQuNzc3MzQ0IDQxNy4yMTg3NSAxOTUuOTQ5MjE5IDQyOC42Mjg5MDYgMTk3Ljk2NDg0NCBMIDQyOC42Mjg5MDYgMjA0LjAwMzkwNiBDIDQxOS4wNjY0MDYgMjAyLjgzMjAzMSA0MDguMzI0MjE5IDIwMS44MjAzMTIgMzk4Ljc1NzgxMiAyMDEuODIwMzEyIEMgMzc4LjExNzE4OCAyMDEuODIwMzEyIDM2NS4xOTUzMTIgMjA3LjM1OTM3NSAzNjUuMTk1MzEyIDIyMy40NzI2NTYgQyAzNjUuMTk1MzEyIDIzMC44NTU0NjkgMzY3LjM3NSAyMzUuMzkwNjI1IDM3Mi4wNzQyMTkgMjM4LjU3NDIxOSBDIDM3Ny4yNzczNDQgMjQyLjEwMTU2MiAzODUuNSAyNDQuOTUzMTI1IDM5Ny40MTQwNjIgMjQ4LjMwODU5NCBDIDQxMC4wMDM5MDYgMjUxLjgzNTkzOCA0MTkuNDAyMzQ0IDI1NS4wMjczNDQgNDI2LjExMzI4MSAyNTkuODg2NzE5IEMgNDMzLjUgMjY1LjQyOTY4OCA0MzcuMTkxNDA2IDI3Mi44MTY0MDYgNDM3LjE5MTQwNiAyODQuMzk0NTMxIEMgNDM3LjE5MTQwNiAzMTEuMjQ2MDk0IDQxMi4xODM1OTQgMzIwLjY0MDYyNSAzODQuOTk2MDk0IDMyMC42NDA2MjUgQyAzNzIuNzQ2MDk0IDMyMC42NDA2MjUgMzU4Ljk4NDM3NSAzMTkuNDY4NzUgMzQ2LjM5ODQzOCAzMTcuMjg1MTU2ICIvPgo8cGF0aCBmaWxsLXJ1bGU9Im5vbnplcm8iIGZpbGw9InJnYig1NS42ODY5NTElLCA4LjIzNTE2OCUsIDIyLjM1MjYlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDU0Mi45MjE4NzUgMjU3LjU0Mjk2OSBDIDU0Mi45MjE4NzUgMjE2LjkyNTc4MSA1MzIuMDE1NjI1IDIwMS4xNTIzNDQgNTA2LjgzOTg0NCAyMDEuMTUyMzQ0IEMgNDgxLjY2Nzk2OSAyMDEuMTUyMzQ0IDQ3MC43NTc4MTIgMjE3LjI2NTYyNSA0NzAuNzU3ODEyIDI1Ny41NDI5NjkgQyA0NzAuNzU3ODEyIDI5OC4xNTYyNSA0ODEuNjY3OTY5IDMxNC4yNjU2MjUgNTA2LjgzOTg0NCAzMTQuMjY1NjI1IEMgNTMyLjAxNTYyNSAzMTQuMjY1NjI1IDU0Mi45MjE4NzUgMjk4LjE1NjI1IDU0Mi45MjE4NzUgMjU3LjU0Mjk2OSBNIDQ1MS4xMjEwOTQgMjU3Ljg3ODkwNiBDIDQ1MS4xMjEwOTQgMjE3LjA5NzY1NiA0NzEuOTMzNTk0IDE5NC40NDE0MDYgNTA2LjgzOTg0NCAxOTQuNDQxNDA2IEMgNTQxLjkxNDA2MiAxOTQuNDQxNDA2IDU2Mi41NTg1OTQgMjE3LjA5NzY1NiA1NjIuNTU4NTk0IDI1Ny44Nzg5MDYgQyA1NjIuNTU4NTk0IDI5OC40ODgyODEgNTQxLjkxNDA2MiAzMjAuOTgwNDY5IDUwNi44Mzk4NDQgMzIwLjk4MDQ2OSBDIDQ3MS45MzM1OTQgMzIwLjk4MDQ2OSA0NTEuMTIxMDk0IDI5OC40ODgyODEgNDUxLjEyMTA5NCAyNTcuODc4OTA2ICIvPgo8cGF0aCBmaWxsLXJ1bGU9Im5vbnplcm8iIGZpbGw9InJnYig1NS42ODY5NTElLCA4LjIzNTE2OCUsIDIyLjM1MjYlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDU5MC4wODU5MzggMjIxLjI4OTA2MiBMIDU5MC4wODU5MzggMzE5LjYzNjcxOSBMIDU4Mi41MzEyNSAzMTkuNjM2NzE5IEwgNTgyLjUzMTI1IDE5NS43ODEyNSBMIDU5My43NzczNDQgMTk1Ljc4MTI1IEwgNjY3Ljk1NzAzMSAyOTEuNDQxNDA2IEwgNjY3Ljk1NzAzMSAxOTUuNzgxMjUgTCA2NzUuNTA3ODEyIDE5NS43ODEyNSBMIDY3NS41MDc4MTIgMzE5LjYzNjcxOSBMIDY2NS40NDE0MDYgMzE5LjYzNjcxOSBaIE0gNTkwLjA4NTkzOCAyMjEuMjg5MDYyICIvPgo8cGF0aCBmaWxsLXJ1bGU9Im5vbnplcm8iIGZpbGw9InJnYig1NS42ODY5NTElLCA4LjIzNTE2OCUsIDIyLjM1MjYlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDY5NS40ODA0NjkgMjU3Ljg3ODkwNiBDIDY5NS40ODA0NjkgMjEyLjU2NjQwNiA3MTkuMzEyNSAxOTQuNzc3MzQ0IDc1OC45MTc5NjkgMTk0Ljc3NzM0NCBDIDc2OS44MjgxMjUgMTk0Ljc3NzM0NCA3ODIuNDE0MDYyIDE5NS45NDkyMTkgNzkzLjMyNDIxOSAxOTcuOTY0ODQ0IEwgNzkzLjMyNDIxOSAyMDQuMDAzOTA2IEMgNzgzLjkyNTc4MSAyMDIuODMyMDMxIDc3My41MTk1MzEgMjAxLjgyNDIxOSA3NjQuMjg5MDYyIDIwMS44MjQyMTkgQyA3MjUuMzU1NDY5IDIwMS44MjQyMTkgNzE1LjExNzE4OCAyMTUuMjUgNzE1LjExNzE4OCAyNTcuNTM5MDYyIEMgNzE1LjExNzE4OCAzMDAgNzI2LjAyNzM0NCAzMTMuNTkzNzUgNzYyLjEwOTM3NSAzMTMuNTkzNzUgQyA3NjcuODE2NDA2IDMxMy41OTM3NSA3NzMuNTE5NTMxIDMxMy4yNTc4MTIgNzc4Ljg5MDYyNSAzMTIuNzUzOTA2IEwgNzc4Ljg5MDYyNSAyNTkuMzg2NzE5IEwgNzUxLjg3MTA5NCAyNTkuMzg2NzE5IEwgNzUxLjg3MTA5NCAyNTIuNjcxODc1IEwgNzk3LjAxNTYyNSAyNTIuNjcxODc1IEwgNzk3LjAxNTYyNSAzMTguMTI1IEMgNzg1LjA5NzY1NiAzMTkuOTcyNjU2IDc3MS42NzU3ODEgMzIwLjY0MDYyNSA3NTkuMDg5ODQ0IDMyMC42NDA2MjUgQyA3MTkuMTQ0NTMxIDMyMC42NDA2MjUgNjk1LjQ4MDQ2OSAzMDQuMTk5MjE5IDY5NS40ODA0NjkgMjU3Ljg3ODkwNiAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoNTUuNjg2OTUxJSwgOC4yMzUxNjglLCAyMi4zNTI2JSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSA4ODMuNzg1MTU2IDIyMC4xMTcxODggTCA4NTMuNzQyMTg4IDMxOS42MzY3MTkgTCA4MzcuMjk2ODc1IDMxOS42MzY3MTkgTCA4MDcuMDg5ODQ0IDE5NS43ODEyNSBMIDgyNi4yMTg3NSAxOTUuNzgxMjUgTCA4NTEuNzMwNDY5IDMwMC41MDM5MDYgTCA4ODMuNzg1MTU2IDE5NS43ODEyNSBMIDg5NS4zNjMyODEgMTk1Ljc4MTI1IEwgOTI2LjkxNzk2OSAzMDAuMTcxODc1IEwgOTUyLjQyNTc4MSAxOTUuNzgxMjUgTCA5NTkuODA4NTk0IDE5NS43ODEyNSBMIDkyOS42MDE1NjIgMzE5LjYzNjcxOSBMIDkxMy45OTIxODggMzE5LjYzNjcxOSBaIE0gODgzLjc4NTE1NiAyMjAuMTE3MTg4ICIvPgo8cGF0aCBmaWxsLXJ1bGU9Im5vbnplcm8iIGZpbGw9InJnYig1NS42ODY5NTElLCA4LjIzNTE2OCUsIDIyLjM1MjYlKSIgZmlsbC1vcGFjaXR5PSIxIiBkPSJNIDEwNjAuMDA3ODEyIDI1Ny41NDI5NjkgQyAxMDYwLjAwNzgxMiAyMTYuOTI1NzgxIDEwNDkuMDk3NjU2IDIwMS4xNTIzNDQgMTAyMy45MjU3ODEgMjAxLjE1MjM0NCBDIDk5OC43NTM5MDYgMjAxLjE1MjM0NCA5ODcuODQzNzUgMjE3LjI2NTYyNSA5ODcuODQzNzUgMjU3LjU0Mjk2OSBDIDk4Ny44NDM3NSAyOTguMTU2MjUgOTk4Ljc1MzkwNiAzMTQuMjY1NjI1IDEwMjMuOTI1NzgxIDMxNC4yNjU2MjUgQyAxMDQ5LjA5NzY1NiAzMTQuMjY1NjI1IDEwNjAuMDA3ODEyIDI5OC4xNTYyNSAxMDYwLjAwNzgxMiAyNTcuNTQyOTY5IE0gOTY4LjIwNzAzMSAyNTcuODc4OTA2IEMgOTY4LjIwNzAzMSAyMTcuMDk3NjU2IDk4OS4wMTk1MzEgMTk0LjQ0MTQwNiAxMDIzLjkyNTc4MSAxOTQuNDQxNDA2IEMgMTA1OSAxOTQuNDQxNDA2IDEwNzkuNjQ0NTMxIDIxNy4wOTc2NTYgMTA3OS42NDQ1MzEgMjU3Ljg3ODkwNiBDIDEwNzkuNjQ0NTMxIDI5OC40ODgyODEgMTA1OSAzMjAuOTgwNDY5IDEwMjMuOTI1NzgxIDMyMC45ODA0NjkgQyA5ODkuMDE5NTMxIDMyMC45ODA0NjkgOTY4LjIwNzAzMSAyOTguNDg4MjgxIDk2OC4yMDcwMzEgMjU3Ljg3ODkwNiAiLz4KPHBhdGggZmlsbC1ydWxlPSJub256ZXJvIiBmaWxsPSJyZ2IoNTUuNjg2OTUxJSwgOC4yMzUxNjglLCAyMi4zNTI2JSkiIGZpbGwtb3BhY2l0eT0iMSIgZD0iTSAxMDk5LjYxNzE4OCAxOTUuNzgxMjUgTCAxMTE4LjQxNDA2MiAxOTUuNzgxMjUgTCAxMTE4LjQxNDA2MiAzMTIuOTIxODc1IEwgMTE3NS45NzY1NjIgMzEyLjkyMTg3NSBMIDExNzUuOTc2NTYyIDMxOS42MzY3MTkgTCAxMDk5LjYxNzE4OCAzMTkuNjM2NzE5IFogTSAxMDk5LjYxNzE4OCAxOTUuNzgxMjUgIi8+Cjwvc3ZnPgo="
LOGO_ICON_PNG_B64 = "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"


def _logo_icon():
    try:
        import base64 as _b64
        import io as _io
        from PIL import Image as _Image
        return _Image.open(_io.BytesIO(_b64.b64decode(LOGO_ICON_PNG_B64)))
    except Exception:
        return None


LOGO_HTML = (
    '<div class="brand-logo"><img alt="SONGWOL" src="data:image/svg+xml;base64,' + LOGO_SVG_B64 + '"/></div>'
)

st.set_page_config(
    page_title="Korea Yarn & Shipment Report",
    page_icon=_logo_icon(),
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Điện thoại / tab trình duyệt để nền lâu thì trang bị "đóng băng" ở dữ liệu (và ngày) cũ.
# Khi người dùng quay lại sau hơn RELOAD_AFTER_MIN phút, tự tải lại trang để lấy dữ liệu mới nhất
# (giữ nguyên địa chỉ có ?gs=...&inv=...). Mã được gắn vào trang cha một lần duy nhất.
RELOAD_AFTER_MIN = 10
_VIS_JS = """
<script>
(function () {
  try {
    var P = window.parent, D = P.document;
    if (P.__bcWatch) { return; }
    P.__bcWatch = true;
    var s = D.createElement('script');
    s.textContent = "(function(){var h=null,LIM=%d*60*1000;" +
      "function onVis(){if(document.hidden){h=Date.now();}" +
      "else if(h!==null&&Date.now()-h>LIM){h=null;location.reload();}}" +
      "document.addEventListener('visibilitychange',onVis);" +
      "window.addEventListener('pageshow',function(e){if(e.persisted){location.reload();}});})();";
    D.head.appendChild(s);
  } catch (e) {}
})();
</script>
""" % RELOAD_AFTER_MIN
# Nhớ link đã nhập NGAY TRONG TRÌNH DUYỆT (localStorage): mở lại app / bấm dấu trang cũ vẫn ra link dùng gần nhất.
_LINK_JS_INNER = r"""
(function () {
  var K = 'bc_links_v1';
  function cur() { var q = new URLSearchParams(location.search); return {gs: q.get('gs') || '', inv: q.get('inv') || '', stk: q.get('stk') || ''}; }
  function load() { try { return JSON.parse(localStorage.getItem(K) || '{}') || {}; } catch (e) { return {}; } }
  function save(o) { try { localStorage.setItem(K, JSON.stringify(o)); } catch (e) {} }
  var c = cur(), sv = load(), last = 0;
  try { last = parseInt(sessionStorage.getItem('bc_redir') || '0', 10) || 0; } catch (e) {}
  if (Date.now() - last > 15000 && ((sv.gs && sv.gs !== c.gs) || (sv.inv && sv.inv !== c.inv) || (sv.stk && sv.stk !== c.stk))) {
    var q = new URLSearchParams(location.search);
    if (sv.gs) q.set('gs', sv.gs);
    if (sv.inv) q.set('inv', sv.inv);
    if (sv.stk) q.set('stk', sv.stk);
    try { sessionStorage.setItem('bc_redir', String(Date.now())); } catch (e) {}
    location.replace(location.pathname + '?' + q.toString());
    return;
  }
  setInterval(function () {
    var n = cur(), o = load(), ch = false;
    if (n.gs && n.gs !== o.gs) { o.gs = n.gs; ch = true; }
    if (n.inv && n.inv !== o.inv) { o.inv = n.inv; ch = true; }
    if (n.stk && n.stk !== o.stk) { o.stk = n.stk; ch = true; }
    if (ch) save(o);
  }, 1500);
})();
"""
_LINK_JS = """
<script>
(function () {
  try {
    var P = window.parent, D = P.document;
    if (P.__bcLinks) { return; }
    P.__bcLinks = true;
    var s = D.createElement('script');
    s.textContent = %s;
    D.head.appendChild(s);
  } catch (e) {}
})();
</script>
""" % __import__("json").dumps(_LINK_JS_INNER)
try:
    import streamlit.components.v1 as _components
    _components.html(_LINK_JS, height=0)
    _components.html(_VIS_JS, height=0)
except Exception:
    pass

# =============================================================================
# ĐA NGÔN NGỮ: TIẾNG VIỆT / ENGLISH / 한국어
# =============================================================================
LANGS = {"vi": "Tiếng Việt", "en": "English", "ko": "한국어"}


def _t(vi, en, ko):
    return {"vi": vi, "en": en, "ko": ko}


TR = {
    "src_header": _t("Nguồn dữ liệu", "Data source", "데이터 소스"),
    "src_gs": _t("Google Sheets / Google Drive", "Google Sheets / Google Drive", "Google Sheets / Google Drive"),
    "src_xlsx": _t("Tải file Excel / CSV", "Upload Excel / CSV file", "Excel / CSV 파일 업로드"),
    "gs_link": _t("Link Google Sheets / Google Drive", "Google Sheets / Google Drive link", "Google Sheets / Google Drive 링크"),
    "gs_help": _t(
        "Dán link Google Sheets hoặc link file Excel (.xlsx) lưu trên Google Drive. Chia sẻ file: 'Bất kỳ ai có đường liên kết' (Người xem).",
        "Paste a Google Sheets link, or the link of an Excel (.xlsx) file stored on Google Drive. Share it as 'Anyone with the link' (Viewer).",
        "Google Sheets 링크 또는 Google Drive에 저장된 Excel(.xlsx) 파일 링크를 붙여넣으세요. '링크가 있는 모든 사용자'(뷰어)로 공유하세요.",
    ),
    "err_perm_drive": _t(
        "Không đọc được file trên Google Drive. Hãy chia sẻ file ở chế độ 'Bất kỳ ai có đường liên kết' (Người xem) và dán đúng link của file.",
        "Cannot read the file on Google Drive. Share it as 'Anyone with the link' (Viewer) and paste the file's own link.",
        "Google Drive 파일을 읽을 수 없습니다. '링크가 있는 모든 사용자'(뷰어)로 공유하고 파일 자체의 링크를 붙여넣으세요.",
    ),
    "ship_drive_link": _t("Link file CSV hóa đơn trên Drive", "Invoice CSV link on Drive", "Drive의 송장 CSV 링크"),
    "ship_drive_help": _t(
        "File commercial-invoice-by-order.csv do tool tự động lưu vào Drive. Chuột phải file → Chia sẻ → 'Bất kỳ ai có đường liên kết' (Người xem) → Sao chép đường liên kết.",
        "The commercial-invoice-by-order.csv saved to Drive by the download tool. Right-click → Share → 'Anyone with the link' (Viewer) → Copy link.",
        "다운로드 도구가 Drive에 저장한 commercial-invoice-by-order.csv. 우클릭 → 공유 → '링크가 있는 모든 사용자'(뷰어) → 링크 복사.",
    ),
    "ship_connected_drive": _t("Đã kết nối file hóa đơn trên Drive • Cập nhật: {t}", "Invoice file on Drive connected • Updated: {t}", "Drive 송장 파일 연결됨 • 업데이트: {t}"),
    "ship_drive_bad_link": _t("Link chưa đúng. Cần link file Drive (drive.google.com/file/d/...) hoặc link Google Sheets.", "Invalid link. Use a Drive file link (drive.google.com/file/d/...) or a Google Sheets link.", "링크가 올바르지 않습니다. Drive 파일 링크(drive.google.com/file/d/...) 또는 Google Sheets 링크를 사용하세요."),
    "src_exp_title": _t("Nguồn dữ liệu & liên kết (link)", "Data sources & links", "데이터 소스 및 링크"),
    "btn_refresh": _t("Làm mới ngay", "Refresh now", "지금 새로고침"),
    "syncing": _t("Đang đồng bộ dữ liệu từ Google Sheets...", "Syncing data from Google Sheets...", "Google Sheets에서 데이터 동기화 중..."),
    "connected": _t(
        "Đã kết nối Google • Cập nhật: **{t}**",
        "Connected to Google • Updated: **{t}**",
        "Google 연결됨 • 업데이트: **{t}**",
    ),
    "err_perm": _t(
        "Không thể đọc file từ Google Sheets. Vui lòng bật quyền chia sẻ 'Bất kỳ ai có đường liên kết -> Người xem' cho file này.",
        "Cannot read the file from Google Sheets. Please enable sharing 'Anyone with the link -> Viewer' for this file.",
        "Google Sheets 파일을 읽을 수 없습니다. '링크가 있는 모든 사용자 -> 뷰어' 공유를 켜 주세요.",
    ),
    "err_http": _t(
        "Lỗi truy cập Google Sheets (HTTP {code}). Hãy kiểm tra lại link và quyền chia sẻ.",
        "Google Sheets access error (HTTP {code}). Please check the link and sharing permission.",
        "Google Sheets 접근 오류 (HTTP {code}). 링크와 공유 권한을 확인하세요.",
    ),
    "err_load": _t(
        "Không thể tải dữ liệu từ Google Sheets: {ex}",
        "Unable to load data from Google Sheets: {ex}",
        "Google Sheets에서 데이터를 불러올 수 없습니다: {ex}",
    ),
    "warn_link": _t("Link Google Sheets chưa đúng định dạng.", "The Google Sheets link format is invalid.", "Google Sheets 링크 형식이 올바르지 않습니다."),
    "upload_label": _t("Chọn file Excel (.xlsx) hoặc CSV", "Choose Excel (.xlsx) or CSV file", "Excel (.xlsx) 또는 CSV 파일 선택"),
    "sheet_label": _t("Chọn Sheet", "Select sheet", "시트 선택"),
    "period_header": _t("Kỳ báo cáo", "Reporting period", "보고 기간"),
    "month_label": _t("Chọn tháng cần báo cáo", "Select reporting month", "보고 월 선택"),
    "date_from": _t("Từ ngày", "From date", "시작일"),
    "date_to": _t("Đến ngày", "To date", "종료일"),
    "no_daily": _t(
        "Chưa có hóa đơn xuất hàng từ ERP trong tháng {m}: thực xuất = 0.",
        "No shipment invoices from ERP in {m} yet: shipped = 0.",
        "{m}에는 ERP 출고 송장이 아직 없습니다: 출고 = 0.",
    ),
    "ship_header": _t("Dữ liệu xuất hàng (ERP)", "Shipment data (ERP)", "출고 데이터 (ERP)"),
    "ship_loaded": _t(
        "Hóa đơn ERP: {rows} dòng • ngày {a} → {b} • khớp {n} mã hàng ({q} pcs)",
        "ERP invoices: {rows} rows • {a} → {b} • matched {n} items ({q} pcs)",
        "ERP 송장: {rows}행 • {a} → {b} • {n}개 품목 일치 ({q} pcs)",
    ),
    "diag_title": _t("Kiểm tra nguồn dữ liệu", "Data source check", "데이터 소스 점검"),
    "diag_main": _t("File báo cáo (Google Sheets)", "Report file (Google Sheets)", "보고서 파일 (Google Sheets)"),
    "diag_inv": _t("File hóa đơn (Drive)", "Invoice file (Drive)", "송장 파일 (Drive)"),
    "diag_fetched": _t("tải lúc", "fetched", "다운로드"),
    "diag_modified": _t("Drive sửa lúc", "Drive modified", "Drive 수정"),
    "diag_server": _t("Google trả lúc", "Google replied", "Google 응답"),
    "diag_hint": _t(
        "Nếu md5 và dung lượng không đổi sau khi bạn đã sửa file trên Google, nghĩa là Google vẫn đang trả bản cũ (chưa đồng bộ xong). Chờ ít phút rồi bấm Làm mới ngay.",
        "If md5 and size do not change after you edited the file on Google, Google is still serving the old copy (sync not finished). Wait a few minutes and press Refresh now.",
        "Google에서 파일을 수정했는데 md5와 크기가 그대로면 Google이 아직 이전 파일을 제공 중입니다(동기화 미완료). 몇 분 뒤 지금 새로고침을 누르세요.",
    ),
    "ship_drive_old": _t(
        "File hóa đơn mà link đang trỏ tới được sửa lần cuối cách đây {h} giờ. Nếu trong thư mục Drive đã có file mới hơn thì link đang trỏ vào BẢN CŨ (Drive đã tạo file mới thay thế): hãy mở file hiện tại trong thư mục → Chia sẻ → Sao chép đường liên kết, dán lại vào ô link.",
        "The invoice file this link points to was last modified {h} hours ago. If the Drive folder has a newer file, the link points to an OLD copy (Drive replaced it with a new file): open the current file → Share → Copy link, and paste it again.",
        "이 링크가 가리키는 송장 파일은 {h}시간 전에 마지막으로 수정되었습니다. Drive 폴더에 더 새로운 파일이 있다면 링크가 이전 파일을 가리키는 것입니다: 현재 파일 → 공유 → 링크 복사 후 다시 붙여넣으세요.",
    ),
    "ship_drive_mod": _t(
        "Bản file trên Drive được sửa lúc: {t}",
        "Drive copy last modified: {t}",
        "Drive 파일 수정 시각: {t}",
    ),
    "ship_today_none": _t(
        "Hôm nay ({d}): file hóa đơn CHƯA có dòng nào. Nếu ERP đã có hóa đơn hôm nay thì tool tự tải về Drive chưa chạy lại — chạy lại tool, rồi bấm Làm mới ngay.",
        "Today ({d}): the invoice file has NO rows yet. If ERP already has invoices today, the auto-download to Drive has not run again — run it, then press Refresh now.",
        "오늘({d}): 송장 파일에 아직 행이 없습니다. ERP에 오늘 송장이 있다면 Drive 자동 다운로드가 다시 실행되지 않은 것입니다 — 실행 후 지금 새로고침을 누르세요.",
    ),
    "ship_today": _t(
        "Hôm nay ({d}): {n} dòng hóa đơn • {q} pcs thuộc báo cáo",
        "Today ({d}): {n} invoice rows • {q} pcs in the report",
        "오늘({d}): 송장 {n}행 • 보고서 해당 {q} pcs",
    ),
    "ship_none": _t(
        "Chưa có dữ liệu xuất hàng: dán link file CSV hóa đơn trên Drive. Khi chưa có, thực xuất tạm tính bằng 0.",
        "No shipment data yet: paste the link of the invoice CSV on Drive. Until then shipped is shown as 0.",
        "출고 데이터가 없습니다: Drive의 송장 CSV 링크를 붙여넣으세요. 그 전에는 출고가 0으로 표시됩니다.",
    ),
    "ship_missing": _t(
        "File hóa đơn thiếu cột bắt buộc: {cols}. Cần có ItemCode, DateInvoice, PcsQty.",
        "The invoice file lacks required column(s): {cols}. ItemCode, DateInvoice and PcsQty are required.",
        "송장 파일에 필수 열이 없습니다: {cols}. ItemCode, DateInvoice, PcsQty가 필요합니다.",
    ),
    "ship_unmatched": _t(
        "{n} mã trong hóa đơn không có trong danh sách báo cáo ({q} pcs): đã bỏ qua.",
        "{n} invoice item code(s) are not in the report list ({q} pcs): ignored.",
        "송장의 {n}개 품목 코드가 보고서 목록에 없습니다 ({q} pcs): 제외됨.",
    ),
    "ship_bad_rows": _t(
        "{n} dòng bị bỏ do ngày hoặc số lượng không hợp lệ.",
        "{n} row(s) skipped because of an invalid date or quantity.",
        "날짜 또는 수량이 올바르지 않아 {n}행을 제외했습니다.",
    ),
    "ship_updated": _t("Số xuất (ERP) cập nhật lúc {t}", "Shipments (ERP) updated at {t}", "출고(ERP) 업데이트: {t}"),
    "filter_header": _t("Bộ lọc sản phẩm", "Product filters", "제품 필터"),
    "f_items": _t("Tên sản phẩm (chọn nhiều)", "Item name (multi-select)", "품명 (다중 선택)"),
    "f_items_ph": _t("Chọn một hoặc nhiều sản phẩm...", "Choose one or more items...", "품목을 하나 이상 선택..."),
    "f_need": _t("Lọc ODER CẦN XUẤT", "Filter ORDER TO SHIP", "출하 필요 수량 필터"),
    "need_cond": _t("Điều kiện Order cần xuất", "Order-to-ship condition", "출하 필요 조건"),
    "need_all": _t("Tất cả", "All", "전체"),
    "need_pos": _t("Cần xuất (> 0)", "Needs shipping (> 0)", "출하 필요 (> 0)"),
    "need_neg": _t("Không cần xuất / Đã dư (<= 0)", "No need / Over-shipped (<= 0)", "출하 불필요 / 초과 (<= 0)"),
    "need_range": _t("Lọc theo khoảng (Từ → Đến)", "Filter by range (From → To)", "범위 필터 (시작 → 끝)"),
    "from_pcs": _t("Từ (pcs)", "From (pcs)", "시작 (pcs)"),
    "to_pcs": _t("Đến (pcs)", "To (pcs)", "끝 (pcs)"),
    "header_title": _t("BÁO CÁO XUẤT HÀNG & SỬ DỤNG SỢI KOREA", "KOREA SHIPMENT & YARN USAGE REPORT", "한국 출하 및 원사 사용 보고서"),
    "header_sub": _t(
        "Hệ thống theo dõi tiến độ xuất hàng, tồn dư container & định mức sợi theo tháng",
        "Monthly tracking of shipment progress, remaining containers and yarn requirements",
        "월별 출하 진행률, 잔여 컨테이너 및 원사 소요량 관리 시스템",
    ),
    "period_badge": _t("Kỳ báo cáo: {m}  |  {p}", "Period: {m}  |  {p}", "보고 기간: {m}  |  {p}"),
    "tab_export": _t("BÁO CÁO XUẤT HÀNG", "SHIPMENT REPORT", "출하 보고서"),
    "tab_yarn": _t("BÁO CÁO TÌNH HÌNH SỬ DỤNG SỢI", "YARN USAGE REPORT", "원사 사용 보고서"),
    "tab_acc": _t("BÁO CÁO PHỤ LIỆU (LABEL / BOX)", "ACCESSORIES REPORT (LABEL / BOX)", "부자재 보고서 (라벨 / 박스)"),
    "acc_kind": _t("Loại phụ liệu", "Accessory type", "부자재 종류"),
    "acc_label": _t("LABEL (nhãn)", "LABEL", "라벨 (LABEL)"),
    "acc_box": _t("BOX (thùng / hộp)", "BOX", "박스 (BOX)"),
    "acc_basis": _t("Số lượng tính theo", "Quantity basis", "수량 기준"),
    "acc_b_goc": _t("ODER gốc (tháng này)", "Original ORDER (this month)", "원 오더 (당월)"),
    "acc_b_can": _t("ODER cần xuất (gồm tồn tháng trước)", "ORDER to ship (incl. carry-over)", "출하 필요 오더 (이월 포함)"),
    "acc_only_rem": _t("Chỉ hiện phụ liệu còn thiếu", "Only show accessories still needed", "잔여 있는 부자재만 표시"),
    "acc_no_cols": _t(
        "File gốc chưa có cột LABEL / BOX ở dòng tiêu đề nên chưa lập được báo cáo phụ liệu.",
        "The source file has no LABEL / BOX column in its header rows, so the accessories report cannot be built.",
        "원본 파일 헤더에 LABEL / BOX 열이 없어 부자재 보고서를 만들 수 없습니다.",
    ),
    "acc_kpi_types": _t("SỐ LOẠI PHỤ LIỆU", "ACCESSORY TYPES", "부자재 종류 수"),
    "acc_kpi_types_sub": _t("{k} có trong tháng {m}", "{k} used in {m}", "{m}월 사용 {k}"),
    "acc_kpi_need": _t("TỔNG PHỤ LIỆU CẦN", "TOTAL REQUIRED", "총 소요 수량"),
    "acc_kpi_need_sub": _t("Theo: {b}", "Basis: {b}", "기준: {b}"),
    "acc_kpi_done": _t("ĐÃ XUẤT (TÍNH VÀO ODER)", "SHIPPED (COUNTED)", "출하 (오더 반영)"),
    "acc_kpi_rem": _t("CÒN LẠI CẦN CHUẨN BỊ", "REMAINING TO PREPARE", "준비해야 할 잔여"),
    "acc_kpi_rem_sub": _t("Từng mã không tính giá trị âm", "Negative values excluded per item", "품목별 음수 제외"),
    "acc_kpi_rate": _t("TỶ LỆ HOÀN THÀNH", "COMPLETION RATE", "완료율"),
    "acc_kpi_rate_sub": _t("Đã xuất / cần", "Shipped / required", "출하 / 필요"),
    "acc_chart_title": _t("Top 15 {k} còn lại nhiều nhất – tháng {m}", "Top 15 {k} by remaining quantity – {m}", "잔여 수량 상위 15 {k} – {m}"),
    "acc_table_title": _t("Chi tiết {k} – tháng {m}", "{k} detail – {m}", "{k} 상세 – {m}"),
    "acc_c_name": _t("TÊN PHỤ LIỆU", "ACCESSORY", "부자재명"),
    "acc_c_items": _t("SỐ MÃ HÀNG", "ITEMS", "품목 수"),
    "acc_c_goc": _t("ODER GỐC THÁNG NÀY", "ORIGINAL ORDER", "당월 원 오더"),
    "acc_c_can": _t("ODER CẦN XUẤT", "ORDER TO SHIP", "출하 필요 오더"),
    "acc_c_done": _t("ĐÃ XUẤT", "SHIPPED", "출하"),
    "acc_c_rem": _t("CÒN LẠI", "REMAINING", "잔여"),
    "acc_c_pct": _t("% HOÀN THÀNH", "% DONE", "완료 %"),
    "acc_pick": _t("Xem các mã hàng dùng phụ liệu", "Show items using accessory", "부자재 사용 품목 보기"),
    "acc_detail_title": _t("Các mã hàng dùng: {n}", "Items using: {n}", "사용 품목: {n}"),
    "acc_unset": _t("(Chưa khai báo)", "(Not declared)", "(미지정)"),
    "acc_empty": _t("Không có phụ liệu nào còn thiếu.", "No accessory is still needed.", "잔여가 있는 부자재가 없습니다."),
    "acc_note": _t(
        "Mỗi pcs hàng dùng 1 đơn vị cho mỗi LABEL / BOX đã khai báo; ô có nhiều tên (cách nhau dấu phẩy) được tính cho từng tên. "
        "CÒN LẠI = số lượng − đã xuất (từng mã hàng, không âm). Đã xuất tính theo khoảng ngày chọn ở thanh bên.",
        "Each pcs uses 1 unit of every declared LABEL / BOX; cells with several names (comma-separated) count for each name. "
        "REMAINING = quantity − shipped (per item, never negative). Shipped follows the date range chosen in the sidebar.",
        "완제품 1pcs당 지정된 LABEL / BOX 각 1개를 사용합니다. 쉼표로 구분된 여러 이름은 각각 계산됩니다. "
        "잔여 = 수량 − 출하 (품목별, 음수 제외). 출하는 사이드바에서 선택한 기간 기준입니다.",
    ),
    "acc_note_box": _t(
        "BOX tính theo THÙNG: số thùng = số pcs ÷ PCS/BOX của từng mã hàng, làm tròn lên số nguyên (ODER gốc, ODER cần xuất, đã xuất và còn lại đều quy ra thùng).",
        "BOX is counted in CARTONS: cartons = pcs ÷ PCS/BOX of each item, rounded up to a whole number (order, shipped and remaining are all converted to cartons).",
        "BOX는 박스 수 기준: 박스 수 = pcs ÷ 품목별 PCS/BOX, 올림 처리 (오더, 출하, 잔여 모두 박스로 환산).",
    ),
    "acc_missing_ppb": _t(
        "{n} mã hàng chưa có số PCS/BOX trong file gốc nên tạm tính 1 pcs = 1 thùng. Hãy bổ sung cột PCS/BOX để số thùng chính xác.",
        "{n} items have no PCS/BOX in the source file, so 1 pcs = 1 carton is assumed. Please fill in the PCS/BOX column for accurate carton counts.",
        "{n}개 품목은 원본 파일에 PCS/BOX가 없어 1pcs = 1박스로 임시 계산했습니다. PCS/BOX 열을 채워 주세요.",
    ),
    "acc_unit_box": _t("thùng", "cartons", "박스"),
    "acc_c_ppb": _t("PCS/BOX", "PCS/BOX", "PCS/BOX"),
    "stock_link": _t("Link file tồn kho WH (ton-kho-erp.csv) trên Drive", "WH stock file link (ton-kho-erp.csv) on Drive", "Drive의 WH 재고 파일(ton-kho-erp.csv) 링크"),
    "stock_help": _t(
        "Tùy chọn. File CSV tồn kho do tool erp_ton_kho_to_drive.py tải về Drive. Cần cột ItemCode và EndQty.",
        "Optional. The stock CSV downloaded to Drive by erp_ton_kho_to_drive.py. Needs ItemCode and EndQty columns.",
        "선택 사항. erp_ton_kho_to_drive.py 가 Drive에 저장한 재고 CSV. ItemCode, EndQty 열이 필요합니다.",
    ),
    "stock_connected": _t("Đã kết nối file tồn kho WH • Cập nhật: {t}", "WH stock file connected • Updated: {t}", "WH 재고 파일 연결됨 • 업데이트: {t}"),
    "stock_loaded": _t(
        "Tồn kho WH: {rows} dòng • khớp {n} mã hàng trong báo cáo ({q} pcs)",
        "WH stock: {rows} rows • {n} report items matched ({q} pcs)",
        "WH 재고: {rows}행 • 보고서 품목 {n}개 일치 ({q} pcs)",
    ),
    "stock_missing": _t("File tồn kho thiếu cột: {cols}", "Stock file is missing columns: {cols}", "재고 파일에 열이 없습니다: {cols}"),
    "diag_stock": _t("File tồn kho WH (Drive)", "WH stock file (Drive)", "WH 재고 파일 (Drive)"),
    "col_stock": _t("TỒN WH", "WH STOCK", "WH 재고"),
    "card_stock": _t("Tồn WH", "WH stock", "WH 재고"),
    "s_stock": _t("Tồn WH", "WH stock", "WH 재고"),
    "acc_dl": _t("Tải Excel báo cáo phụ liệu", "Download accessories Excel", "부자재 보고서 Excel 다운로드"),
    "tab_detail": _t("BÁO CÁO CHI TIẾT XUẤT HÀNG", "SHIPMENT DETAIL REPORT", "출하 상세 보고서"),
    "det_none": _t(
        "Chưa có dữ liệu hóa đơn ERP. Hãy dán link file CSV hóa đơn ở thanh bên (mục Dữ liệu xuất hàng).",
        "No ERP invoice data yet. Paste the invoice CSV link in the sidebar (Shipment data).",
        "ERP 인보이스 데이터가 없습니다. 사이드바에 인보이스 CSV 링크를 붙여넣으세요.",
    ),
    "det_f_date": _t("Ngày xuất (DateInvoice)", "Ship date (DateInvoice)", "출하일 (DateInvoice)"),
    "det_f_inv": _t("Số invoice", "Invoice no.", "인보이스 번호"),
    "det_f_inv_ph": _t("Tất cả invoice", "All invoices", "전체 인보이스"),
    "det_f_item": _t("Tên hàng", "Item name", "품명"),
    "det_f_item_ph": _t("Tất cả tên hàng", "All item names", "전체 품명"),
    "det_view": _t("Cách xem", "View", "보기"),
    "det_v_inv": _t("Theo invoice", "By invoice", "인보이스별"),
    "det_v_line": _t("Từng dòng hàng", "Line items", "품목별 상세"),
    "det_kick1": _t("Chi tiết xuất hàng — {a} → {b}", "Shipment detail — {a} → {b}", "출하 상세 — {a} → {b}"),
    "det_kick2": _t("Quy cách & trọng lượng xuất", "Packing & weight shipped", "포장 및 출하 중량"),
    "det_k_pcs": _t("TỔNG SỐ LƯỢNG XUẤT", "TOTAL SHIPPED", "총 출하 수량"),
    "det_k_pcs_sub": _t("{n} dòng hàng", "{n} line items", "{n}개 품목 라인"),
    "det_k_inv": _t("SỐ INVOICE", "INVOICES", "인보이스 수"),
    "det_k_inv_sub": _t("{n} ngày xuất", "{n} ship days", "출하일 {n}일"),
    "det_k_items": _t("SỐ TÊN HÀNG", "ITEM NAMES", "품명 수"),
    "det_k_items_sub": _t("{n} mã hàng", "{n} item codes", "품목 코드 {n}개"),
    "det_k_avg": _t("TRUNG BÌNH / NGÀY XUẤT", "AVERAGE / SHIP DAY", "출하일 평균"),
    "det_k_avg_sub": _t("Chỉ tính ngày có xuất", "Ship days only", "출하가 있는 날만 계산"),
    "det_k_inner": _t("SỐ LƯỢNG INNER", "INNER QTY", "이너 수량"),
    "det_k_carton": _t("SỐ CARTON", "CARTONS", "카톤 수"),
    "det_k_net": _t("TRỌNG LƯỢNG TỊNH", "NET WEIGHT", "순중량"),
    "det_k_inner_sub": _t("InnerQty", "InnerQty", "InnerQty"),
    "det_k_carton_sub": _t("CartonQty", "CartonQty", "CartonQty"),
    "det_k_net_sub": _t("NetWeight", "NetWeight", "NetWeight"),
    "det_chart_share": _t("Tỷ trọng theo tên hàng", "Share by item name", "품명별 비중"),
    "det_chart_daily": _t("Số lượng xuất theo ngày", "Shipped quantity by day", "일별 출하 수량"),
    "det_chart_top": _t("Top tên hàng xuất nhiều nhất", "Top shipped item names", "출하량 상위 품명"),
    "det_others": _t("Khác", "Others", "기타"),
    "det_tbl_title": _t("Danh sách xuất hàng", "Shipment list", "출하 목록"),
    "det_empty": _t("Không có dòng nào khớp bộ lọc.", "No rows match the filters.", "필터에 맞는 행이 없습니다."),
    "det_capped": _t(
        "Đang hiển thị {a}/{b} dòng đầu tiên. Tải Excel để xem đầy đủ.",
        "Showing the first {a} of {b} rows. Download Excel for the full list.",
        "처음 {a}/{b}행만 표시합니다. 전체는 Excel로 받으세요.",
    ),
    "det_miss_title": _t(
        "Dòng hóa đơn CHƯA khớp báo cáo: {n} dòng • {q} pcs (bấm để xem)",
        "Invoice lines NOT matched to the report: {n} rows • {q} pcs (click to view)",
        "보고서와 일치하지 않는 송장 행: {n}행 • {q} pcs (클릭하여 보기)",
    ),
    "det_miss_hint": _t(
        "Các dòng dưới đây có ItemCode không nằm trong cột ERP SW CODE của file Google nên KHÔNG được tính vào báo cáo. Nếu là hàng của báo cáo, hãy thêm mã vào cột ERP SW CODE (nhiều mã ngăn bằng dấu ;), rồi bấm Làm mới ngay.",
        "These lines have an ItemCode that is not in the ERP SW CODE column of the Google file, so they are NOT counted. If they belong to the report, add the code to ERP SW CODE (separate several codes with ;), then press Refresh now.",
        "아래 행은 ItemCode가 Google 파일의 ERP SW CODE 열에 없어 집계되지 않습니다. 보고서 품목이면 ERP SW CODE에 코드를 추가(여러 코드는 ;로 구분)한 뒤 지금 새로고침을 누르세요.",
    ),
    "det_dl": _t("Tải Excel chi tiết", "Download detail Excel", "상세 Excel 다운로드"),
    "det_c_date": _t("Ngày xuất", "Ship date", "출하일"),
    "det_c_inv": _t("Invoice", "Invoice", "인보이스"),
    "det_c_code": _t("Mã ERP", "ERP code", "ERP 코드"),
    "det_c_item": _t("Tên hàng", "Item name", "품명"),
    "det_c_inner": _t("Inner", "Inner", "이너"),
    "det_c_pcs": _t("Số lượng (pcs)", "Qty (pcs)", "수량 (pcs)"),
    "det_c_carton": _t("Carton", "Carton", "카톤"),
    "det_c_net": _t("Net (kg)", "Net (kg)", "순중량 (kg)"),
    "det_c_lines": _t("Số dòng", "Lines", "라인 수"),
    "det_c_items": _t("Số tên hàng", "Item names", "품명 수"),
    "det_sheet2": _t("Theo invoice", "By invoice", "인보이스별"),
    "kick_overview": _t(
        "Tổng quan tiến độ xuất hàng — Tháng {m}",
        "Shipment progress overview — {m}",
        "출하 진행 현황 — {m}",
    ),
    "kpi_need": _t("ODER CẦN XUẤT", "ORDER TO SHIP", "출하 필요 수량"),
    "kpi_need_sub": _t("Order gốc: {n} pcs", "Original order: {n} pcs", "원 오더: {n} pcs"),
    "kpi_exp": _t("THỰC XUẤT", "SHIPPED", "실제 출하"),
    "kpi_exp_sub": _t("Kỳ {p}", "Period {p}", "기간 {p}"),
    "kpi_rem": _t("REMAIN TỔNG", "TOTAL REMAIN", "총 잔량"),
    "kpi_rem_sub": _t(
        "Chỉ cộng mã còn thiếu (REMAIN > 0)",
        "Only items still short (REMAIN > 0)",
        "부족 품목만 합산 (REMAIN > 0)",
    ),
    "kpi_rate": _t("TỶ LỆ HOÀN THÀNH", "COMPLETION RATE", "달성률"),
    "kpi_rate_sub": _t("1 - (Remain / Order tháng)", "1 - (Remain / Monthly order)", "1 - (잔량 / 월 오더)"),
    "kick_remain": _t(
        "Phân tích tồn dư cần xuất thêm (REMAIN > 0) — Tháng {m}",
        "Remaining quantity to ship (REMAIN > 0) — {m}",
        "추가 출하 필요 잔량 분석 (REMAIN > 0) — {m}",
    ),
    "kpi_rem_qty": _t("ODER REMAIN {m}", "REMAIN ORDER {m}", "잔여 오더 {m}"),
    "kpi_rem_qty_sub": _t("Tổng {n} mã còn thiếu", "{n} items still short", "부족 품목 {n}개"),
    "kpi_rem_kg": _t("KHỐI LƯỢNG ODER REMAIN {m}", "REMAIN ORDER WEIGHT {m}", "잔여 오더 중량 {m}"),
    "kpi_rem_kg_sub": _t("Quy đổi theo Weight (kg/pcs)", "Converted by Weight (kg/pcs)", "중량(kg/pcs) 기준 환산"),
    "kpi_cont": _t("SỐ LƯỢNG CONT REMAIN", "REMAINING CONTAINERS", "잔여 컨테이너 수"),
    "kpi_cont_sub": _t("Định mức 6,000 kg / cont", "Standard 6,000 kg / container", "기준 6,000 kg / 컨테이너"),
    "chart_total": _t("Biểu đồ tổng tiến độ", "Overall progress", "전체 진행률"),
    "pie_done": _t("Thực xuất", "Shipped", "출하 완료"),
    "pie_missing": _t("Còn thiếu", "Remaining", "미출하"),
    "pie_center": _t("ĐÃ XUẤT / CẦN XUẤT", "SHIPPED / REQUIRED", "출하 / 필요"),
    "no_chart": _t("Chưa có số liệu để vẽ biểu đồ tổng.", "No data available for the chart.", "차트를 그릴 데이터가 없습니다."),
    "tbl_title": _t("Bảng tiến độ xuất hàng", "Shipment progress table", "출하 진행 현황표"),
    "mode_remain": _t("ODER REMAIN (REMAIN > 0)", "REMAIN ORDERS (REMAIN > 0)", "잔여 오더 (REMAIN > 0)"),
    "mode_over": _t("ODER OVER (REMAIN < 0)", "OVER-SHIPPED (REMAIN < 0)", "초과 출하 (REMAIN < 0)"),
    "mode_all": _t("TẤT CẢ DỮ LIỆU", "ALL DATA", "전체 데이터"),
    "view_table": _t("Bảng", "Table", "표"),
    "view_card": _t("Thẻ", "Cards", "카드"),
    "legend_gray": _t("Xám nhạt: Tỷ lệ '-' (≤ 0% hoặc Order = 0)", "Light gray: Rate '-' (≤ 0% or Order = 0)", "연회색: 달성률 '-' (≤ 0% 또는 오더 = 0)"),
    "legend_pink": _t("Hồng nhạt: 0% < Tỷ lệ % ≤ 100%", "Light pink: 0% < Rate % ≤ 100%", "연분홍: 0% < 달성률 % ≤ 100%"),
    "legend_blue": _t("Xanh da trời nhạt: Tỷ lệ % > 100%", "Light blue: Rate % > 100%", "연하늘: 달성률 % > 100%"),
    "col_erp": _t("MÃ ERP", "ERP CODE", "ERP 코드"),
    "col_item": _t("TÊN HÀNG", "ITEM NAME", "품명"),
    "col_color": _t("MÀU SẮC", "COLOR", "색상"),
    "col_prev": _t("ODER REMAIN THÁNG TRƯỚC", "PREV. MONTH REMAIN", "전월 잔량"),
    "col_order": _t("ODER THÁNG NÀY", "THIS MONTH ORDER", "당월 오더"),
    "col_need": _t("ODER CẦN XUẤT", "ORDER TO SHIP", "출하 필요 수량"),
    "col_exp": _t("THỰC XUẤT", "SHIPPED", "실제 출하"),
    "col_rem": _t("REMAIN", "REMAIN", "잔량"),
    "col_pct": _t("Tỷ lệ %", "Rate %", "달성률 %"),
    "total_label": _t("TỔNG CỘNG", "TOTAL", "합계"),
    "total_items": _t("({n} mã)", "({n} items)", "({n}개 품목)"),
    "s_prev": _t("Remain tháng trước", "Prev. month remain", "전월 잔량"),
    "s_order": _t("Order tháng này", "This month order", "당월 오더"),
    "s_need": _t("Order cần xuất", "Order to ship", "출하 필요"),
    "s_exp": _t("Thực xuất", "Shipped", "출하"),
    "s_rem": _t("Remain", "Remain", "잔량"),
    "s_rate": _t("Tỷ lệ", "Rate", "달성률"),
    "note_remain": _t(
        "Cột REMAIN ở dòng tổng chỉ cộng các giá trị dương (đã loại bỏ giá trị âm).",
        "The REMAIN total only adds positive values (negative values excluded).",
        "합계의 잔량은 양수 값만 합산합니다 (음수 제외).",
    ),
    "card_need": _t("Cần xuất", "To ship", "출하 필요"),
    "card_exp": _t("Thực xuất", "Shipped", "출하"),
    "card_rem": _t("Remain", "Remain", "잔량"),
    "cards_more": _t(
        "Hiển thị {a}/{b} mã đầu tiên. Dùng bộ lọc hoặc chuyển sang chế độ Bảng để xem đầy đủ.",
        "Showing the first {a}/{b} items. Use filters or switch to Table view to see all.",
        "처음 {a}/{b}개 품목만 표시합니다. 필터를 사용하거나 표 보기로 전환하세요.",
    ),
    "cards_empty": _t("Không có mã hàng nào phù hợp bộ lọc.", "No items match the filters.", "필터에 맞는 품목이 없습니다."),
    "search_ph": _t("Tìm mã ERP, tên hàng hoặc màu...", "Search ERP code, item or color...", "ERP 코드, 품명 또는 색상 검색..."),
    "sort_label": _t("Sắp xếp", "Sort", "정렬"),
    "sort_file": _t("Thứ tự trong file gốc", "Original file order", "원본 파일 순서"),
    "sort_remain": _t("REMAIN giảm dần", "REMAIN high → low", "잔량 많은 순"),
    "sort_pct": _t("Tỷ lệ % giảm dần", "Rate % high → low", "달성률 높은 순"),
    "sort_need": _t("ODER CẦN XUẤT giảm dần", "ORDER TO SHIP high → low", "출하 필요 수량 많은 순"),
    "showing": _t("Đang hiển thị {a} / {b} mã", "Showing {a} / {b} items", "{b}개 중 {a}개 표시 중"),
    "more_btn": _t("Xem thêm {n} mã", "Show {n} more", "{n}개 더 보기"),
    "err_format": _t(
        "Không đọc được dữ liệu từ sheet này. Vui lòng kiểm tra đúng mẫu file (tiêu đề ở dòng 3, dữ liệu từ dòng 4). Chi tiết: {ex}",
        "Cannot read data from this sheet. Please check the file template (headers on row 3, data from row 4). Details: {ex}",
        "이 시트의 데이터를 읽을 수 없습니다. 파일 양식(3행 제목, 4행부터 데이터)을 확인하세요. 상세: {ex}",
    ),
    "err_empty": _t("Sheet này chưa có dòng dữ liệu nào.", "This sheet has no data rows.", "이 시트에 데이터 행이 없습니다."),
    "data_updated": _t("Dữ liệu cập nhật lúc {t}", "Data updated at {t}", "데이터 업데이트: {t}"),
    "special_title": _t("Quy trình đặc biệt", "Special processes", "특수 공정"),
    "days_left": _t(
        "Từ <b>{d}</b> đến hết <b>{m}</b> (trừ CN & lễ): <b>{n} ngày</b>",
        "From <b>{d}</b> to end of <b>{m}</b> (excl. Sundays & holidays): <b>{n} days</b>",
        "<b>{d}</b>부터 <b>{m}</b> 말까지 (일요일·공휴일 제외): <b>{n}일</b>",
    ),
    "month_over": _t(
        "Tháng <b>{m}</b> đã kết thúc (<b>0 ngày</b> còn lại)",
        "<b>{m}</b> has ended (<b>0 days</b> left)",
        "<b>{m}</b> 종료 (잔여 <b>0일</b>)",
    ),
    "no_special_col": _t(
        "Không tìm thấy cột **QUY TRÌNH ĐẶC BIỆT** trong file Excel.",
        "Column **SPECIAL PROCESS (QUY TRÌNH ĐẶC BIỆT)** not found in the Excel file.",
        "Excel 파일에서 **특수 공정 (QUY TRÌNH ĐẶC BIỆT)** 열을 찾을 수 없습니다.",
    ),
    "sp_col": _t("QUY TRÌNH ĐẶC BIỆT", "SPECIAL PROCESS", "특수 공정"),
    "sp_order": _t("ODER THÁNG NÀY", "THIS MONTH ORDER", "당월 오더"),
    "sp_remain": _t("TỔNG REMAIN", "TOTAL REMAIN", "총 잔량"),
    "sp_avg": _t("TRUNG BÌNH (pcs/ngày)", "AVG (pcs/day)", "일평균 (pcs/일)"),
    "dl_export": _t(
        "Tải xuống báo cáo xuất hàng tháng {m} (.xlsx)",
        "Download shipment report {m} (.xlsx)",
        "{m} 출하 보고서 다운로드 (.xlsx)",
    ),
    "weight_label": _t("Định mức trọng lượng (kg/pcs)", "Weight basis (kg/pcs)", "중량 기준 (kg/pcs)"),
    "w_fabric": _t("Fabric Weight (Trọng lượng sợi mộc)", "Fabric Weight (greige yarn weight)", "Fabric Weight (원단 중량)"),
    "w_finish": _t("Weight (Trọng lượng thành phẩm)", "Weight (finished product weight)", "Weight (완제품 중량)"),
    "qty_label": _t("Cơ sở tính lượng sợi cần dùng", "Basis for yarn requirement", "소요 원사량 산정 기준"),
    "q_need": _t("Theo ODER CẦN XUẤT (chỉ tính mã > 0)", "By ORDER TO SHIP (items > 0 only)", "출하 필요 수량 기준 (0 초과 품목만)"),
    "q_order": _t("Theo ODER THÁNG NÀY (Order gốc)", "By THIS MONTH ORDER (original)", "당월 오더 기준 (원 오더)"),
    "yarn_filter": _t("Lọc theo loại sợi (chọn nhiều)", "Filter by yarn type (multi-select)", "원사 종류 필터 (다중 선택)"),
    "yarn_ph": _t("Tất cả loại sợi...", "All yarn types...", "모든 원사 종류..."),
    "yk_need": _t("TỔNG SỢI CẦN DÙNG", "TOTAL YARN REQUIRED", "총 소요 원사"),
    "yk_need_sub": _t("Tháng {m} ({w})", "{m} ({w})", "{m} ({w})"),
    "yk_used": _t("SỢI ĐÃ XUẤT TRONG KỲ", "YARN SHIPPED IN PERIOD", "기간 내 출고 원사"),
    "yk_rem": _t("SỢI CÒN CẦN THÊM", "YARN STILL NEEDED", "추가 필요 원사"),
    "yk_rem_sub": _t("Cần chuẩn bị sản xuất", "To prepare for production", "생산 준비 필요"),
    "yk_rate": _t("TỶ LỆ ĐÃ DÙNG", "USAGE RATE", "사용률"),
    "yk_rate_sub": _t("Sợi đã xuất / Tổng cần dùng", "Yarn shipped / Total required", "출고 원사 / 총 소요량"),
    "yarn_detail": _t(
        "Chi tiết nhu cầu sợi theo từng loại — Tháng {m}",
        "Yarn demand by type — {m}",
        "원사 종류별 소요량 — {m}",
    ),
    "yc_type": _t("LOẠI SỢI", "YARN TYPE", "원사 종류"),
    "yc_items": _t("Số mã hàng", "Items", "품목 수"),
    "yc_qty": _t("SL cần sản xuất (pcs)", "Qty to produce (pcs)", "생산 필요 수량 (pcs)"),
    "yc_shipped": _t("SL thực xuất (pcs)", "Qty shipped (pcs)", "출하 수량 (pcs)"),
    "yc_need_kg": _t("Sợi cần dùng (kg)", "Yarn required (kg)", "소요 원사 (kg)"),
    "yc_used_kg": _t("Sợi đã xuất (kg)", "Yarn shipped (kg)", "출고 원사 (kg)"),
    "yc_rem_kg": _t("Sợi còn cần (kg)", "Yarn remaining (kg)", "잔여 원사 (kg)"),
    "yc_share": _t("Tỷ trọng (%)", "Share (%)", "비중 (%)"),
    "yarn_share_title": _t("Tỷ trọng từng loại sợi ({m})", "Yarn share by type ({m})", "원사 종류별 비중 ({m})"),
    "pie_center_kg": _t("kg cần dùng", "kg required", "kg 소요"),
    "no_yarn": _t("Không có nhu cầu sợi trong tháng này.", "No yarn demand this month.", "이번 달 원사 소요량이 없습니다."),
    "monthly_title": _t(
        "Tổng hợp lượng sợi cần dùng theo từng tháng (kg)",
        "Monthly yarn requirement (kg)",
        "월별 소요 원사량 (kg)",
    ),
    "total_kg_col": _t("TỔNG CỘNG (kg)", "TOTAL (kg)", "합계 (kg)"),
    "dl_yarn": _t("Tải xuống báo cáo sử dụng sợi (.xlsx)", "Download yarn usage report (.xlsx)", "원사 사용 보고서 다운로드 (.xlsx)"),
    "welcome_sub": _t(
        "Dán link báo cáo ERP / Google Sheets hoặc tải file Excel, CSV ở thanh bên trái để bắt đầu xem báo cáo",
        "Paste an ERP report / Google Sheets link or upload an Excel or CSV file in the sidebar to start",
        "사이드바에 ERP 보고서 / Google Sheets 링크를 붙여넣거나 Excel, CSV 파일을 업로드하여 시작하세요",
    ),
    "welcome_info": _t(
        "Dán **Link Google Sheets** (đã bật chia sẻ *Bất kỳ ai có đường liên kết -> Người xem*) hoặc chọn chế độ **Tải file Excel (.xlsx)** ở thanh bên trái.",
        "Paste a **Google Sheets link** (sharing set to *Anyone with the link -> Viewer*) or choose **Upload Excel file (.xlsx)** in the sidebar.",
        "사이드바에서 **Google Sheets 링크**(공유: *링크가 있는 모든 사용자 -> 뷰어*)를 붙여넣거나 **Excel 파일 업로드 (.xlsx)**를 선택하세요.",
    ),
}

LANG = "vi"


def t(key, **kw):
    s = TR[key].get(LANG) or TR[key]["vi"]
    return s.format(**kw) if kw else s


# Tên cột nội bộ (giữ nguyên để tính toán) -> khóa dịch hiển thị
COLKEY = {
    "MÃ ERP": "col_erp",
    "TÊN HÀNG": "col_item",
    "MÀU SẮC": "col_color",
    "ODER REMAIN THÁNG TRƯỚC": "col_prev",
    "ODER THÁNG NÀY": "col_order",
    "ODER CẦN XUẤT": "col_need",
    "THỰC XUẤT": "col_exp",
    "REMAIN": "col_rem",
    "TỒN WH": "col_stock",
    "Tỷ lệ %": "col_pct",
}
TOTAL_MARK = "TỔNG CỘNG"

# =============================================================================
# GIAO DIỆN & CSS (EXECUTIVE BI DASHBOARD - BẢNG MÀU TƯƠI SÁNG)
# =============================================================================
st.markdown(
    """
    <style>
    html, body, [class*="st-"], .stMarkdown, label, p { font-size: 16px; }
    .stApp {
        background: linear-gradient(180deg, #EAF2FF 0%, #F6F9FF 38%, #FFF8EE 100%);
        background-attachment: fixed;
    }
    .block-container { padding-top: 1.4rem !important; padding-bottom: 2.4rem !important; }

    /* ---------- Nút mở/đóng thanh bên (thanh bên ẩn khi không dùng) ---------- */
    [data-testid="stExpandSidebarButton"], [data-testid="collapsedControl"] button,
    [data-testid="stSidebarCollapseButton"] button {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4) !important;
        color: #FFFFFF !important; border-radius: 12px !important;
        box-shadow: 0 6px 14px rgba(29,78,216,0.30);
    }
    [data-testid="stExpandSidebarButton"] svg, [data-testid="collapsedControl"] svg,
    [data-testid="stSidebarCollapseButton"] svg { color: #FFFFFF !important; fill: #FFFFFF !important; }
    [data-testid="stExpandSidebarButton"]:hover { filter: brightness(1.1); }

    /* ---------- Sidebar ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #E3EEFF 0%, #EEF6FF 55%, #F4EEFF 100%);
        border-right: 1px solid #C7D9F5;
    }
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {
        color: #1E3A8A; font-weight: 800; font-size: 19px;
        padding-bottom: 4px; border-bottom: 3px solid #38BDF8; display: inline-block;
    }
    section[data-testid="stSidebar"] label p { font-size: 15px; font-weight: 600; color: #1E293B; }

    /* ---------- Banner ---------- */
    .dashboard-header {
        position: relative; overflow: hidden;
        background: linear-gradient(135deg, #FFFFFF 0%, #FFF5F7 55%, #F9E3E9 100%);
        padding: 26px 28px 24px 28px; border-radius: 20px; color: #3B0A1A; margin-bottom: 20px;
        border: 1px solid #EBC9D2; border-top: 6px solid #8B1538;
        box-shadow: 0 10px 28px rgba(139, 21, 56, 0.16);
        display: flex; flex-direction: column; align-items: center; text-align: center; gap: 10px;
    }
    .dashboard-header::before {
        content: ""; position: absolute; right: -60px; top: -80px; width: 260px; height: 260px;
        border-radius: 50%; background: rgba(139,21,56,0.07);
    }
    .dashboard-header::after {
        content: ""; position: absolute; left: -50px; bottom: -90px; width: 220px; height: 220px;
        border-radius: 50%; background: rgba(139,21,56,0.06);
    }
    .dashboard-header > * { position: relative; z-index: 1; }
    .brand-logo {
        display: inline-flex; align-items: center; justify-content: center; background: transparent;
        padding: 2px 0; margin: 0 auto 6px auto;
    }
    .brand-logo img { height: 52px; width: auto; display: block; }
    .dashboard-title { font-size: 30px; font-weight: 900; letter-spacing: 0.6px; margin: 0; color: #7A1230; line-height: 1.2; }
    .dashboard-subtitle { font-size: 16px; color: #3F3F46; font-weight: 500; margin-top: 4px; }
    .period-badge {
        background: #8B1538; border: 1px solid #8B1538;
        padding: 9px 22px; border-radius: 999px; font-size: 15px; font-weight: 700; color: #FFFFFF;
        box-shadow: 0 4px 12px rgba(139,21,56,0.28);
    }
    .dashboard-header .updated-note { color: #52525B !important; font-weight: 600; opacity: 1; }

    /* ---------- Nhãn nhóm ---------- */
    .section-kicker {
        display: flex; align-items: center; justify-content: center; gap: 14px;
        font-size: 14.5px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.9px;
        color: #1E3A8A; margin: 6px 0 12px 0; text-align: center;
    }
    .section-kicker::before, .section-kicker::after {
        content: ""; flex: 1; height: 3px; border-radius: 3px;
        background: linear-gradient(90deg, transparent, #38BDF8);
    }
    .section-kicker::after { background: linear-gradient(90deg, #38BDF8, transparent); }

    /* ---------- Thẻ KPI ---------- */
    .kpi-card {
        position: relative; overflow: hidden; text-align: center; container-type: inline-size;
        background: linear-gradient(135deg, var(--c1), var(--c2));
        border-radius: 18px; padding: 18px 12px 16px 12px; color: #FFFFFF; height: 100%;
        box-shadow: 0 8px 20px -6px var(--c1);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .kpi-card::after {
        content: ""; position: absolute; right: -28px; top: -28px; width: 110px; height: 110px;
        border-radius: 50%; background: rgba(255,255,255,0.16);
    }
    .kpi-card:hover { transform: translateY(-3px); box-shadow: 0 14px 26px -8px var(--c1); }
    .kpi-card > * { position: relative; z-index: 1; }
    .kpi-label {
        font-size: 13.5px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.6px;
        color: rgba(255,255,255,0.92); display: block; margin-bottom: 6px;
    }
    .kpi-value { font-size: clamp(17px, 13cqw, 34px); font-weight: 900; color: #FFFFFF; line-height: 1.15; margin-bottom: 4px; white-space: nowrap; }
    .kpi-unit { font-size: 16px; font-weight: 700; color: rgba(255,255,255,0.88); margin-left: 5px; }
    .kpi-sub { font-size: 13px; color: rgba(255,255,255,0.88); margin-top: 3px; }

    /* ---------- Tabs ---------- */
    .stTabs [data-baseweb="tab-list"], [data-testid="stTabs"] [role="tablist"] {
        gap: 8px; background: #FFFFFF; padding: 7px; border-radius: 16px;
        border: 1px solid #D6E4FA; box-shadow: 0 4px 12px rgba(30,64,175,0.08);
        overflow-x: auto; flex-wrap: nowrap; scrollbar-width: none; justify-content: center;
    }
    .stTabs [data-baseweb="tab-list"]::-webkit-scrollbar, [data-testid="stTabs"] [role="tablist"]::-webkit-scrollbar { display: none; }
    .stTabs [data-baseweb="tab"], [data-testid="stTabs"] [role="tab"] {
        border-radius: 11px; padding: 11px 24px; font-weight: 800; font-size: 15.5px;
        letter-spacing: 0.4px; color: #475569; height: auto; white-space: nowrap; background: transparent;
    }
    .stTabs [data-baseweb="tab"]:hover, [data-testid="stTabs"] [role="tab"]:hover { background: #EAF2FF; color: #1D4ED8; }
    .stTabs [aria-selected="true"], [data-testid="stTabs"] [role="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4) !important;
        color: #FFFFFF !important; box-shadow: 0 6px 14px rgba(29,78,216,0.30);
    }
    .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"],
    [data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"],
    [data-testid="stTabs"] [role="tablist"] > :not([role="tab"]) { display: none !important; }
    [data-testid="stTabs"] [class*="SelectionIndicator"] { display: none !important; }
    [data-testid="stTabs"] [role="tab"] p { font-size: 15.5px; font-weight: 800; color: inherit; margin: 0; }

    /* ---------- Khung trắng ---------- */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF; border-radius: 18px !important;
        border: 1px solid #D6E4FA !important; box-shadow: 0 6px 18px rgba(30,64,175,0.07);
        padding: 14px 16px !important;
    }
    div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] h4) {
        background-color: #FFFFFF; border-radius: 18px !important; border: 1px solid #D6E4FA !important;
        box-shadow: 0 6px 18px rgba(30,64,175,0.07); padding: 14px 16px !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"] h4, .stApp h4 {
        text-align: center; font-size: 19px !important; font-weight: 900 !important;
        color: #1E3A8A; padding: 0 0 12px 0 !important; margin-bottom: 8px; line-height: 1.25;
        background: linear-gradient(90deg, #1D4ED8, #06B6D4) bottom center / 64px 4px no-repeat;
    }

    /* ---------- Bảng HTML căn giữa ---------- */
    .tbl-wrap {
        overflow: auto; border-radius: 14px; border: 1px solid #CFE0F7; background: #FFFFFF;
    }
    table.tbl { border-collapse: separate; border-spacing: 0; width: 100%; min-width: 640px; text-align: center; }
    table.tbl thead th {
        position: sticky; top: 0; z-index: 2; text-align: center; vertical-align: middle;
        background: linear-gradient(135deg, #1E3A8A, #2563EB); color: #FFFFFF;
        font-size: 14px; font-weight: 800; padding: 12px 8px; line-height: 1.25;
        border-right: 1px solid rgba(255,255,255,0.18);
    }
    table.tbl tbody td {
        text-align: center; vertical-align: middle; font-size: 15.5px; color: #0F172A;
        padding: 10px 8px; border-bottom: 1px solid #E6EEF9; white-space: nowrap;
    }
    table.tbl tbody td.neg { color: #DC2626; font-weight: 700; }
    table.tbl tbody tr:hover td { filter: brightness(0.96); }
    table.tbl tr.total td {
        position: sticky; bottom: 0; z-index: 1; background: #FDE68A !important;
        font-weight: 900; color: #111827; border-top: 2px solid #F59E0B;
    }
    .bar { position: relative; min-width: 120px; height: 24px; background: #E2E8F0; border-radius: 999px; overflow: hidden; }
    .bar > span { position: absolute; left: 0; top: 0; bottom: 0; background: linear-gradient(90deg, #06B6D4, #2563EB); border-radius: 999px; }
    .bar > b { position: relative; z-index: 1; font-size: 13.5px; line-height: 24px; color: #0F172A; }

    /* ---------- Chú giải / ghi chú ---------- */
    .legend-row { display: flex; gap: 10px; font-size: 13.5px; margin: 4px 0 12px 0; flex-wrap: wrap; justify-content: center; }
    .legend-row span { background: #F1F5F9; color: #111827; padding: 5px 12px; border-radius: 8px; font-weight: 600; }
    .sw { display: inline-block; width: 12px; height: 12px; border-radius: 3px; margin-right: 7px; vertical-align: -1px; }
    .sum-bar {
        background: linear-gradient(90deg, #FEF3C7, #FDE68A); color: #111827; padding: 11px 16px;
        border-radius: 12px; font-size: 14.5px; font-weight: 700; display: flex; justify-content: space-around;
        flex-wrap: wrap; gap: 8px 16px; border: 1px solid #F59E0B; margin-top: 10px; text-align: center;
    }
    .info-chip {
        text-align: center; padding: 9px 12px; border-radius: 12px; font-size: 14px; margin-bottom: 12px;
        background: #E0F2FE; color: #075985; border: 1px solid #7DD3FC;
    }
    .info-chip.off { background: #F1F5F9; color: #475569; border-color: #CBD5E1; }
    .note-small { text-align: center; font-size: 13px; color: #64748B; margin-top: 6px; }

    /* ---------- Thẻ mã hàng (chế độ Thẻ, mặc định) ---------- */
    .cards-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 10px; }
    .item-card {
        background: #FFFFFF; border: 1px solid #D6E4FA; border-left: 5px solid var(--tone, #94A3B8);
        border-radius: 12px; padding: 9px 11px; text-align: center; min-width: 0;
        box-shadow: 0 2px 8px rgba(30,64,175,0.07);
    }
    .item-row { display: flex; align-items: center; gap: 7px; flex-wrap: nowrap; min-width: 0; }
    .item-erp {
        flex: 0 0 auto; font-size: 12.5px; font-weight: 800; color: #1E3A8A;
        background: #E8F0FE; padding: 2px 7px; border-radius: 6px;
    }
    .item-name {
        flex: 1 1 auto; min-width: 0; font-size: 14.5px; font-weight: 800; color: #0F172A;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis; text-align: left;
    }
    .item-color {
        flex: 0 1 auto; max-width: 78px; font-size: 12.5px; color: #475569; font-weight: 600;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    }
    .item-pct {
        flex: 0 0 auto; font-size: 13px; font-weight: 900; color: #0F172A;
        background: var(--tone-bg, #E5E7EB); padding: 2px 9px; border-radius: 999px;
    }
    .item-bar { height: 6px; background: #E2E8F0; border-radius: 999px; margin: 8px 0 7px 0; overflow: hidden; }
    .item-bar > span { display: block; height: 100%; background: var(--tone, #2563EB); border-radius: 999px; }
    .item-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }
    .item-grid div { background: #F1F6FE; border-radius: 8px; padding: 4px 2px; min-width: 0; }
    .item-grid div.stk { background: #E6F7F1; }
    .item-grid div.stk b { color: #047857; }
    .item-grid b { display: block; font-size: 14.5px; color: #0F172A; line-height: 1.2; }
    .item-grid small { font-size: 10.5px; color: #64748B; text-transform: uppercase; letter-spacing: 0.3px; }

    .item-card { transition: transform 0.12s ease, box-shadow 0.12s ease; }
    .item-card:hover { transform: translateY(-2px); box-shadow: 0 8px 18px rgba(30,64,175,0.16); }
    .count-badge { text-align: center; font-size: 13.5px; font-weight: 700; color: #475569; margin: 2px 0 10px 0; }
    .updated-note { font-size: 13px; color: #DBF4FF; opacity: 0.92; }

    /* ---------- Nút tải xuống ---------- */
    .stDownloadButton { display: flex; justify-content: center; }
    .stDownloadButton button {
        background: linear-gradient(135deg, #1D4ED8, #06B6D4); color: #FFFFFF; border: none;
        font-weight: 800; font-size: 16px; padding: 0.7rem 1.8rem; border-radius: 14px;
        box-shadow: 0 8px 18px rgba(29,78,216,0.28);
    }
    .stDownloadButton button:hover { filter: brightness(1.08); color: #FFFFFF; }

    div[data-testid="stElementContainer"]:has(.kpi-row-marker) { display: none; }
    div[data-testid="stRadio"] > div[role="radiogroup"] { justify-content: center; }

    /* ===== TABLET ===== */
    @media (max-width: 992px) {
        .dashboard-title { font-size: 25px; }
        .kpi-value { font-size: 29px; }
    }

    /* ===== THANH TAB TRÊN MÀN HÌNH HẸP: 3 ô đều nhau, chữ xuống dòng (không bị tràn / cắt mất tab) ===== */
    @media (max-width: 900px) {
        .stTabs [data-baseweb="tab-list"], [data-testid="stTabs"] [role="tablist"] {
            display: grid !important; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 6px;
            overflow: visible !important; padding: 6px;
        }
        .stTabs [data-baseweb="tab"], [data-testid="stTabs"] [role="tab"] {
            width: 100%; min-width: 0; padding: 8px 4px !important; white-space: normal !important;
            display: flex; align-items: center; justify-content: center; text-align: center;
        }
        [data-testid="stTabs"] [role="tab"] p {
            font-size: 12.5px !important; line-height: 1.25; letter-spacing: 0.1px; overflow-wrap: anywhere;
        }
    }
    @media (max-width: 380px) {
        [data-testid="stTabs"] [role="tab"] p { font-size: 11px !important; }
    }

    /* ===== ĐIỆN THOẠI ===== */
    @media (max-width: 768px) {
        .block-container { padding: 0.8rem 0.65rem 1.5rem 0.65rem !important; }
        .dashboard-header { padding: 18px 14px; border-radius: 16px; }
        .dashboard-title { font-size: 20px; }
        .brand-logo { padding: 0; margin-bottom: 4px; }
        .brand-logo img { height: 38px; }
        .dashboard-subtitle { font-size: 13.5px; }
        .period-badge { font-size: 13px; padding: 7px 14px; }
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] {
            flex-wrap: wrap !important; gap: 0.6rem !important;
        }
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 calc(50% - 0.6rem) !important; min-width: calc(50% - 0.6rem) !important;
            width: calc(50% - 0.6rem) !important;
        }
        .kpi-card { padding: 14px 8px 12px 8px; border-radius: 14px; }
        .kpi-label { font-size: 11.5px; }
        .kpi-value { font-size: 23px; }
        .kpi-unit { font-size: 13px; }
        .kpi-sub { font-size: 11.5px; }
        .section-kicker { font-size: 12.5px; gap: 8px; }
        .stTabs [data-baseweb="tab"] { padding: 9px 14px; font-size: 13.5px; }
        div[data-testid="stVerticalBlockBorderWrapper"] { padding: 10px 8px !important; }
        div[data-testid="stVerticalBlockBorderWrapper"] h4 { font-size: 16.5px !important; }
        table.tbl tbody td { font-size: 14px; padding: 9px 6px; }
        .stDownloadButton button { width: 100%; }
    }
    @media (max-width: 380px) {
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
        div[data-testid="stElementContainer"]:has(.kpi-row-marker) + div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            flex: 1 1 100% !important; min-width: 100% !important; width: 100% !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# =============================================================================
# TIỆN ÍCH GIAO DIỆN
# =============================================================================
CHART_COLORS = [
    "#2563EB", "#06B6D4", "#10B981", "#F59E0B",
    "#EF4444", "#8B5CF6", "#EC4899", "#64748B",
]
MONTH_PALETTE = [
    "#06B6D4", "#2563EB", "#8B5CF6", "#EC4899", "#F59E0B", "#10B981",
    "#EF4444", "#14B8A6", "#6366F1", "#F97316", "#84CC16", "#64748B",
]
PLOT_CONFIG = {"displayModeBar": False}


def _has_width(fn):
    try:
        return "width" in inspect.signature(fn).parameters
    except (TypeError, ValueError):
        return False


# use_container_width đã bị loại bỏ ở Streamlit mới -> tự chọn tham số phù hợp phiên bản
STRETCH_PLOT = {"width": "stretch"} if _has_width(st.plotly_chart) else {"use_container_width": True}
STRETCH_BTN = {"width": "stretch"} if _has_width(st.button) else {"use_container_width": True}
CARDS_STEP = 60

THEMES = {
    "blue": ("#1D4ED8", "#3B82F6"),
    "green": ("#059669", "#34D399"),
    "amber": ("#D97706", "#FBBF24"),
    "violet": ("#7C3AED", "#A78BFA"),
    "red": ("#DC2626", "#FB7185"),
    "cyan": ("#0891B2", "#22D3EE"),
    "teal": ("#0D9488", "#2DD4BF"),
}


def make_fig(traces, height=360, legend_bottom=True, **layout):
    """Dựng biểu đồ với định dạng thống nhất; layout bổ sung ghi đè mặc định. Chỉ cấu hình layout một lần."""
    base = dict(
        height=height,
        margin=dict(t=16, b=12, l=8, r=8),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, Segoe UI, Roboto, sans-serif", size=14, color="#1E293B"),
        hoverlabel=dict(bgcolor="#0F172A", font=dict(color="#FFFFFF", size=14), bordercolor="#0F172A"),
        colorway=CHART_COLORS,
    )
    if legend_bottom:
        base["legend"] = dict(
            orientation="h", y=-0.1, x=0.5, xanchor="center",
            font=dict(size=13.5), bgcolor="rgba(0,0,0,0)",
        )
    base.update(layout)
    return go.Figure(data=traces, layout=base)


def kpi_row_marker():
    """Đánh dấu hàng KPI kế tiếp để CSS xếp 2 thẻ / hàng trên điện thoại."""
    st.markdown('<span class="kpi-row-marker"></span>', unsafe_allow_html=True)


def render_kpi_card(label, value, unit="", theme="blue", sub=""):
    c1, c2 = THEMES[theme]
    unit_html = f'<span class="kpi-unit">{unit}</span>' if unit else ""
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    st.markdown(
        f'<div class="kpi-card" style="--c1:{c1}; --c2:{c2};">'
        f'<span class="kpi-label">{label}</span>'
        f'<div class="kpi-value">{value}{unit_html}</div>'
        f"{sub_html}</div>",
        unsafe_allow_html=True,
    )


def html_table(df, headers=None, fmt=None, row_style=None, raw_cols=(), max_height=None, is_total=None):
    """Bảng HTML căn giữa, cỡ chữ lớn, tiêu đề cố định, cuộn ngang trên điện thoại."""
    headers = headers or {}
    fmt = fmt or {}
    cols = list(df.columns)
    head = "".join(f"<th>{html.escape(str(headers.get(c, c)))}</th>" for c in cols)
    columns = [df[c].tolist() for c in cols]
    total_label = t("total_label")
    body = []
    for row_vals in zip(*columns):
        r = dict(zip(cols, row_vals))
        total = bool(is_total(r)) if is_total else False
        style = row_style(r) if (row_style and not total) else ""
        cells = []
        for c, v in zip(cols, row_vals):
            cls = ""
            if c in raw_cols and c in fmt:
                txt = fmt[c](v)
            elif isinstance(v, numbers.Number) and not isinstance(v, bool):
                if pd.isna(v):
                    txt = "-"
                else:
                    f = fmt.get(c)
                    txt = f(v) if callable(f) else (f.format(v) if f else f"{v:,.0f}")
                    if v < 0:
                        cls = ' class="neg"'
            else:
                sv = str(v)
                txt = html.escape(total_label if sv == TOTAL_MARK else sv)
            cells.append(f"<td{cls}>{txt}</td>")
        tr_attr = ' class="total"' if total else (f' style="background:{style};"' if style else "")
        body.append(f"<tr{tr_attr}>{''.join(cells)}</tr>")
    h = f"max-height:{max_height}px;" if max_height else ""
    return (
        f'<div class="tbl-wrap" style="{h}"><table class="tbl"><thead><tr>{head}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></div>'
    )


def pct_row_bg(row):
    """Màu nền dòng theo Tỷ lệ % hiển thị."""
    pct_str = str(row["Tỷ lệ %"]).strip()
    if pct_str == "-":
        return "#E5E7EB"
    try:
        return "#FCE7F3" if float(pct_str.replace("%", "")) <= 100 else "#E0F2FE"
    except ValueError:
        return "#E5E7EB"


def render_item_cards(df, max_cards=CARDS_STEP):
    """Thẻ mã hàng theo ĐÚNG thứ tự của df (mặc định = thứ tự trong file gốc). Có cột TỒN WH thì thêm ô thứ 4."""
    if df.empty:
        st.info(t("cards_empty"))
        return
    shown = df.head(max_cards)
    lbl_need, lbl_exp, lbl_rem, lbl_stk = t("card_need"), t("card_exp"), t("card_rem"), t("card_stock")
    with_stock = "TỒN WH" in shown.columns
    stocks = shown["TỒN WH"].tolist() if with_stock else [0] * len(shown)
    n_cells = 4 if with_stock else 3
    parts = []
    for erp, nm, col, pct_str, need, exp, rem, stk in zip(
        shown["MÃ ERP"].tolist(), shown["TÊN HÀNG"].tolist(), shown["MÀU SẮC"].tolist(),
        shown["Tỷ lệ %"].tolist(), shown["ODER CẦN XUẤT"].tolist(),
        shown["THỰC XUẤT"].tolist(), shown["REMAIN"].tolist(), stocks,
    ):
        pct_str = str(pct_str).strip()
        if pct_str == "-":
            tone, tone_bg, width = "#94A3B8", "#E5E7EB", 0
        else:
            try:
                pv = float(pct_str.replace("%", ""))
            except ValueError:
                pv = 0.0
            width = min(max(pv, 0), 100)
            tone, tone_bg = ("#0EA5E9", "#E0F2FE") if pv > 100 else ("#EC4899", "#FCE7F3")
        name = html.escape(str(nm))
        color = html.escape(str(col))
        stk_cell = f'<div class="stk"><b>{int(stk):,}</b><small>{lbl_stk}</small></div>' if with_stock else ""
        parts.append(
            f'<div class="item-card" style="--tone:{tone}; --tone-bg:{tone_bg};">'
            f'<div class="item-row">'
            f'<span class="item-erp">{html.escape(str(erp))}</span>'
            f'<span class="item-name" title="{name}">{name}</span>'
            f'<span class="item-color" title="{color}">{color}</span>'
            f'<span class="item-pct">{pct_str}</span></div>'
            f'<div class="item-bar"><span style="width:{width}%;"></span></div>'
            f'<div class="item-grid" style="grid-template-columns:repeat({n_cells},1fr);">'
            f'<div><b>{int(need):,}</b><small>{lbl_need}</small></div>'
            f'<div><b>{int(exp):,}</b><small>{lbl_exp}</small></div>'
            f'<div><b>{int(rem):,}</b><small>{lbl_rem}</small></div>'
            f'{stk_cell}'
            f"</div></div>"
        )
    st.markdown(f'<div class="cards-grid">{"".join(parts)}</div>', unsafe_allow_html=True)


def _more_cards():
    st.session_state["cards_limit"] = st.session_state.get("cards_limit", CARDS_STEP) + CARDS_STEP


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def xlsx_button(label, make_bytes, file_name):
    """Nút tải Excel: file chỉ được tạo khi người dùng bấm (không tốn thời gian ở mỗi lần thao tác)."""
    kw = dict(label=label, file_name=file_name, mime=XLSX_MIME, type="primary")
    try:
        st.download_button(data=make_bytes, **kw)          # Streamlit mới: tạo dữ liệu khi bấm
    except Exception:
        st.download_button(data=make_bytes(), **kw)        # Streamlit cũ: tạo sẵn


def build_shipment_xlsx(table_df_with_total, sp_df, display_cols, m_code, lang):
    """Dựng file Excel báo cáo xuất hàng (được cache để không dựng lại ở mỗi lần tương tác)."""
    buffer = io.BytesIO()
    export_headers = {c: t(COLKEY[c]) for c in display_cols}
    export_df = table_df_with_total.copy()
    export_df.loc[export_df["MÃ ERP"] == TOTAL_MARK, "MÃ ERP"] = t("total_label")
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        sheet_exp_name = f"Report_{m_code}"
        export_df.rename(columns=export_headers).to_excel(writer, index=False, sheet_name=sheet_exp_name)
        ws = writer.sheets[sheet_exp_name]
        fill_gray = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
        fill_pink = PatternFill(start_color="FCE7F3", end_color="FCE7F3", fill_type="solid")
        fill_blue = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
        fill_total = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
        bold_font = Font(bold=True)
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col_idx in range(1, len(display_cols) + 1):
            ws.cell(row=1, column=col_idx).alignment = center
            ws.cell(row=1, column=col_idx).font = bold_font
            ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 18

        erp_list = table_df_with_total["MÃ ERP"].tolist()
        pct_list = table_df_with_total["Tỷ lệ %"].tolist()
        for idx_row, (erp, pct_raw) in enumerate(zip(erp_list, pct_list)):
            excel_row = idx_row + 2
            is_tot = erp == TOTAL_MARK
            if is_tot:
                row_fill = fill_total
            else:
                pct_str = str(pct_raw).strip()
                if pct_str == "-":
                    row_fill = fill_gray
                else:
                    try:
                        row_fill = fill_pink if float(pct_str.replace("%", "")) <= 100 else fill_blue
                    except ValueError:
                        row_fill = fill_gray
            for col_idx in range(1, len(display_cols) + 1):
                cell = ws.cell(row=excel_row, column=col_idx)
                cell.fill = row_fill
                cell.alignment = center
                if is_tot:
                    cell.font = bold_font

        sp_export = sp_df.copy()
        sp_export.loc[sp_export["QUY TRÌNH ĐẶC BIỆT"] == TOTAL_MARK, "QUY TRÌNH ĐẶC BIỆT"] = t("total_label")
        sp_export.rename(columns={
            "QUY TRÌNH ĐẶC BIỆT": t("sp_col"),
            "ODER THÁNG NÀY (pcs)": t("sp_order"),
            "TỔNG REMAIN (pcs)": t("sp_remain"),
            "TRUNG BÌNH (pcs/ngày)": t("sp_avg"),
        }).to_excel(writer, index=False, sheet_name="Special_Process")
    return buffer.getvalue()


def _num_col(raw, names, key):
    """Cột số tuỳ chọn của file hóa đơn: không có thì trả về 0."""
    if key not in names:
        return pd.Series(0.0, index=raw.index)
    return pd.to_numeric(
        raw[names[key]].astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce"
    ).fillna(0.0)


def _text_col(raw, names, *keys):
    for k in keys:
        if k in names:
            return raw[names[k]].astype(str).str.strip()
    return pd.Series("", index=raw.index)


@st.cache_data(show_spinner=False, max_entries=2)
def invoice_detail_cached(inv_md5, _file_bytes):
    """Bảng chi tiết từng dòng hóa đơn ERP (ngày, invoice, khách hàng, mã, tên hàng, inner, pcs, carton, net kg)."""
    if _file_bytes[:2] == b"PK":
        raw = pd.read_excel(io.BytesIO(_file_bytes), dtype=str).fillna("")
    else:
        try:
            text = _file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = _file_bytes.decode("cp1252", errors="replace")
        raw = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    names = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in raw.columns}
    for key, label in INVOICE_COLS.items():
        if key not in names:
            raise InvoiceFormatError([label])
    d_raw = raw[names["dateinvoice"]].astype(str).str.strip()
    day = pd.to_datetime(d_raw, format="%Y%m%d", errors="coerce")
    left = day.isna() & (d_raw != "")
    if left.any():
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            day[left] = pd.to_datetime(d_raw[left], errors="coerce")
    code = raw[names["itemcode"]].map(norm_item_code)
    inv_name = _text_col(raw, names, "invoicename", "invoiceno", "keyinvoiceno")
    inv_no = _text_col(raw, names, "invoiceno", "keyinvoiceno")
    inv_name = inv_name.where(inv_name != "", inv_no)
    det = pd.DataFrame({
        "day": day.dt.normalize(),
        "invoice": inv_name,
        "code": code,
        "item": _text_col(raw, names, "itemname"),
        "inner": _num_col(raw, names, "innerqty"),
        "pcs": _num_col(raw, names, "pcsqty"),
        "carton": _num_col(raw, names, "cartonqty"),
        "net": _num_col(raw, names, "netweight"),
    })
    det["item"] = det["item"].where(det["item"] != "", det["code"])
    det = det[det["day"].notna() & (det["code"] != "")]
    return det.reset_index(drop=True)


@st.cache_data(show_spinner=False, max_entries=4)
def report_codes_cached(data_key, _df_info):
    """Tập mã ERP có trong báo cáo (đã tách các ô nhiều mã như 8970;014652)."""
    out = set()
    for v in _df_info["ERP SW CODE"]:
        out.update(split_item_codes(v))
    return out


@st.cache_data(show_spinner=False, max_entries=4)
def report_code_labels_cached(data_key, _df_info):
    """Mã (đã chuẩn hoá) -> nội dung ô ERP SW CODE của báo cáo, vd '8970' -> '8970;014652' (hiện đủ các mã của hàng)."""
    out = {}
    for cell in _df_info["ERP SW CODE"]:
        for c in split_item_codes(cell):
            out.setdefault(c, str(cell).strip())          # mã thuộc dòng đầu tiên chứa nó (như khi tính số xuất)
    return out


def build_detail_xlsx(det_df, inv_df):
    """File Excel chi tiết xuất hàng đã lọc (dựng khi bấm tải)."""
    buffer = io.BytesIO()
    cols = ["day", "invoice", "erp", "item", "inner", "pcs", "carton", "net"]
    labels = ["det_c_date", "det_c_inv", "det_c_code", "det_c_item",
              "det_c_inner", "det_c_pcs", "det_c_carton", "det_c_net"]
    ex = det_df[cols].copy()
    ex["day"] = ex["day"].dt.strftime("%d/%m/%Y")
    ex.columns = [t(k) for k in labels]
    inv_cols = ["day", "invoice", "lines", "items", "inner", "pcs", "carton", "net"]
    inv_labels = ["det_c_date", "det_c_inv", "det_c_lines", "det_c_items",
                  "det_c_inner", "det_c_pcs", "det_c_carton", "det_c_net"]
    ex2 = inv_df[inv_cols].copy()
    ex2["day"] = ex2["day"].dt.strftime("%d/%m/%Y")
    ex2.columns = [t(k) for k in inv_labels]
    head_fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    head_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for df_x, sheet in ((ex, "Detail"), (ex2, t("det_sheet2")[:30])):
            df_x.to_excel(writer, index=False, sheet_name=sheet)
            ws = writer.sheets[sheet]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for ci in range(1, df_x.shape[1] + 1):
                c = ws.cell(row=1, column=ci)
                c.fill, c.font, c.alignment = head_fill, head_font, center
                letter = c.column_letter
                longest = max([len(str(c.value))] + [len(str(v)) for v in df_x.iloc[:, ci - 1].head(300)])
                ws.column_dimensions[letter].width = min(max(12, longest + 3), 46)
                if pd.api.types.is_numeric_dtype(df_x.iloc[:, ci - 1]):
                    fmt_ = "#,##0.0" if ci == df_x.shape[1] else "#,##0"
                    for r in range(2, df_x.shape[0] + 2):
                        ws.cell(row=r, column=ci).number_format = fmt_
    return buffer.getvalue()


def html_table_merged(df, headers, merge_cols, group_ids, shades, fmt=None):
    """Bảng HTML có GỘP Ô (rowspan) cho các cột merge_cols theo từng nhóm liên tiếp (group_ids).
    Dòng cuối của df là dòng TỔNG CỘNG (cột đầu = TOTAL_MARK)."""
    fmt = fmt or {}
    cols = list(df.columns)
    head = "".join(f"<th>{html.escape(str(headers.get(c, c)))}</th>" for c in cols)
    n = len(df) - 1                                   # số dòng dữ liệu (không tính dòng tổng)
    spans = {}
    k = 0
    while k < n:
        j = k
        while j + 1 < n and group_ids[j + 1] == group_ids[k]:
            j += 1
        spans[k] = j - k + 1
        k = j + 1
    body = []
    for r in range(len(df)):
        row = df.iloc[r]
        is_tot = r == n
        cells = []
        for c in cols:
            v = row[c]
            if is_tot:
                txt = html.escape(t("total_label")) if v == TOTAL_MARK else (
                    "" if isinstance(v, str) else (fmt.get(c, "{:,.0f}").format(v))
                )
                cells.append(f"<td>{txt}</td>")
                continue
            if c in merge_cols:
                if r in spans:
                    sp = spans[r]
                    bg = shades[r]
                    cells.append(
                        f'<td rowspan="{sp}" style="background:{bg};vertical-align:middle;font-weight:700;">'
                        f"{html.escape(str(v))}</td>"
                    )
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                txt = fmt.get(c, "{:,.0f}").format(v)
            else:
                txt = html.escape(str(v))
            cells.append(f"<td>{txt}</td>")
        if is_tot:
            body.append(f'<tr class="total">{"".join(cells)}</tr>')
        else:
            body.append(f'<tr style="background:{shades[r]};">{"".join(cells)}</tr>')
    return (
        f'<div class="tbl-wrap" style="max-height:560px;"><table class="tbl"><thead><tr>{head}</tr></thead>'
        f'<tbody>{"".join(body)}</tbody></table></div>'
    )


def render_detail_tab(inv_bytes, inv_md5, data_key, df_info, default_from, default_to, m_code):
    """Tab BÁO CÁO CHI TIẾT XUẤT HÀNG: lọc theo ngày / số invoice / tên hàng (chỉ các mã có trong báo cáo)."""
    if inv_bytes is None:
        st.info(t("det_none"))
        return
    try:
        det_all = invoice_detail_cached(inv_md5, inv_bytes)
    except Exception as ex:
        st.error(t("err_format", ex=mask_key(ex)))
        return
    if det_all.empty:
        st.warning(t("det_empty"))
        return
    codes = report_codes_cached(data_key, df_info)
    det_full = det_all
    det_all = det_all[det_all["code"].isin(codes)].copy()   # chỉ các mã có trong báo cáo
    labels_map = report_code_labels_cached(data_key, df_info)
    det_all["erp"] = det_all["code"].map(labels_map).fillna(det_all["code"])   # hàng có 2 mã -> hiện cả hai
    if det_all.empty:
        st.warning(t("det_empty"))
        return

    d_lo, d_hi = det_all["day"].min().date(), det_all["day"].max().date()
    d_from = default_from or d_lo
    d_to = default_to or d_hi

    # Bố cục theo thứ tự hiển thị: chỉ số + biểu đồ ở trên, BỘ LỌC ngay phía trên bảng.
    # (Các vùng được tạo trước rồi điền sau, vì biểu đồ phụ thuộc bộ lọc.)
    top_area = st.container()
    filter_area = st.container()
    table_area = st.container()

    # ---------------- Bộ lọc ----------------
    with filter_area:
        with st.container(border=True):
            f1, f2, f3 = st.columns([1.15, 1.35, 1.5], gap="medium")
            with f1:
                try:
                    rng = st.date_input(
                        t("det_f_date"), value=(d_from, d_to), key=f"det_rng_{m_code}", format="DD/MM/YYYY",
                    )
                except TypeError:
                    rng = st.date_input(t("det_f_date"), value=(d_from, d_to), key=f"det_rng_{m_code}")
                if isinstance(rng, (list, tuple)):
                    if len(rng) == 2:
                        a, b = rng
                    elif len(rng) == 1:
                        a = b = rng[0]
                    else:
                        a, b = d_from, d_to
                else:
                    a = b = rng
                if a > b:
                    a, b = b, a
            base = det_all[(det_all["day"] >= pd.Timestamp(a)) & (det_all["day"] <= pd.Timestamp(b))]
            with f2:
                inv_opts = sorted(base["invoice"].unique(), reverse=True)
                sel_inv = st.multiselect(
                    t("det_f_inv"), inv_opts, placeholder=t("det_f_inv_ph"), key="det_inv",
                )
            pool = base[base["invoice"].isin(sel_inv)] if sel_inv else base
            with f3:
                item_opts = sorted(pool["item"].unique())
                sel_item = st.multiselect(
                    t("det_f_item"), item_opts, placeholder=t("det_f_item_ph"), key="det_item",
                )
            view = st.radio(
                t("det_view"), ["inv", "line"], horizontal=True, key="det_view",
                format_func=lambda k: t("det_v_inv") if k == "inv" else t("det_v_line"),
            )

    df = pool[pool["item"].isin(sel_item)] if sel_item else pool
    df = df.sort_values(["day", "invoice", "item"], ascending=[False, True, True], kind="stable")

    if df.empty:
        with top_area:
            st.info(t("det_empty"))
        return

    # ---------------- Chỉ số + biểu đồ ----------------
    tot_pcs = df["pcs"].sum()
    n_inv = df["invoice"].nunique()
    n_days = df["day"].nunique()
    n_item = df["item"].nunique()
    n_code = df["code"].nunique()
    pa, pb = a.strftime("%d/%m/%Y"), b.strftime("%d/%m/%Y")
    by_item = df.groupby("item", as_index=False)["pcs"].sum().sort_values("pcs", ascending=False)

    with top_area:
        left, right = st.columns([2.35, 1.15], gap="medium")
        with left:
            st.markdown(f'<div class="section-kicker">{t("det_kick1", a=pa, b=pb)}</div>', unsafe_allow_html=True)
            kpi_row_marker()
            c1, c2, c3, c4 = st.columns(4, gap="small")
            with c1:
                render_kpi_card(t("det_k_pcs"), f"{tot_pcs:,.0f}", "pcs", "blue", t("det_k_pcs_sub", n=f"{len(df):,}"))
            with c2:
                render_kpi_card(t("det_k_inv"), f"{n_inv:,}", "", "green", t("det_k_inv_sub", n=n_days))
            with c3:
                render_kpi_card(t("det_k_items"), f"{n_item:,}", "", "amber", t("det_k_items_sub", n=n_code))
            with c4:
                render_kpi_card(t("det_k_avg"), f"{tot_pcs / max(n_days, 1):,.0f}", "pcs", "violet", t("det_k_avg_sub"))
            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown(f'<div class="section-kicker">{t("det_kick2")}</div>', unsafe_allow_html=True)
            kpi_row_marker()
            r1, r2, r3 = st.columns(3, gap="small")
            with r1:
                render_kpi_card(t("det_k_inner"), f"{df['inner'].sum():,.0f}", "", "red", t("det_k_inner_sub"))
            with r2:
                render_kpi_card(t("det_k_carton"), f"{df['carton'].sum():,.0f}", "", "cyan", t("det_k_carton_sub"))
            with r3:
                render_kpi_card(t("det_k_net"), f"{df['net'].sum():,.1f}", "kg", "teal", t("det_k_net_sub"))

        with right:
            with st.container(border=True):
                st.markdown(f"#### {t('det_chart_share')}")
                top = by_item.head(6)
                labels = [x if len(x) <= 26 else x[:25] + "…" for x in top["item"]]
                vals = top["pcs"].tolist()
                rest = by_item["pcs"].iloc[6:].sum()
                if rest > 0:
                    labels.append(t("det_others"))
                    vals.append(rest)
                fig = make_fig(
                    [go.Pie(
                        labels=labels, values=vals, hole=0.62, sort=False, textinfo="percent",
                        marker=dict(colors=MONTH_PALETTE[:len(vals)], line=dict(color="#FFFFFF", width=2)),
                        hovertemplate="%{label}<br>%{value:,.0f} pcs (%{percent})<extra></extra>",
                    )],
                    height=300, legend_bottom=True,
                    legend=dict(orientation="h", y=-0.08, x=0.5, xanchor="center", font=dict(size=12)),
                )
                st.plotly_chart(fig, config=PLOT_CONFIG, **STRETCH_PLOT)

        ch1, ch2 = st.columns([1.2, 1], gap="medium")
        with ch1:
            with st.container(border=True):
                st.markdown(f"#### {t('det_chart_daily')}")
                daily = df.groupby("day", as_index=False)["pcs"].sum().sort_values("day")
                fig = make_fig(
                    [go.Bar(
                        x=daily["day"].dt.strftime("%d/%m"), y=daily["pcs"],
                        marker=dict(color="#2563EB", line=dict(width=0)),
                        text=[f"{v:,.0f}" for v in daily["pcs"]] if len(daily) <= 16 else None,
                        textposition="outside", cliponaxis=False,
                        hovertemplate="%{x}<br>%{y:,.0f} pcs<extra></extra>",
                    )],
                    height=330, legend_bottom=False, bargap=0.28,
                    xaxis=dict(type="category", showgrid=False, tickfont=dict(size=12.5)),
                    yaxis=dict(gridcolor="#E2E8F0", tickformat=",", zeroline=False),
                )
                st.plotly_chart(fig, config=PLOT_CONFIG, **STRETCH_PLOT)
        with ch2:
            with st.container(border=True):
                st.markdown(f"#### {t('det_chart_top')}")
                top10 = by_item.head(10).iloc[::-1]
                names = [x if len(x) <= 30 else x[:29] + "…" for x in top10["item"]]
                fig = make_fig(
                    [go.Bar(
                        x=top10["pcs"], y=names, orientation="h",
                        marker=dict(color="#10B981", line=dict(width=0)),
                        customdata=top10["item"],
                        hovertemplate="%{customdata}<br>%{x:,.0f} pcs<extra></extra>",
                    )],
                    height=330, legend_bottom=False, bargap=0.3,
                    xaxis=dict(gridcolor="#E2E8F0", tickformat=",", zeroline=False),
                    yaxis=dict(showgrid=False, tickfont=dict(size=12)),
                    margin=dict(t=16, b=12, l=8, r=16),
                )
                st.plotly_chart(fig, config=PLOT_CONFIG, **STRETCH_PLOT)

    # ---------------- Bảng ----------------
    inv_sum = (
        df.groupby(["day", "invoice"], as_index=False)
        .agg(lines=("code", "size"), items=("item", "nunique"),
             inner=("inner", "sum"), pcs=("pcs", "sum"), carton=("carton", "sum"), net=("net", "sum"))
        .sort_values(["day", "invoice"], ascending=[False, True], kind="stable")
    )
    with table_area:
        with st.container(border=True):
            th, tb = st.columns([3, 1.2], gap="small")
            with th:
                st.markdown(f"#### {t('det_tbl_title')}")
            with tb:
                xlsx_button(
                    t("det_dl"), lambda: build_detail_xlsx(df, inv_sum),
                    f"chi_tiet_xuat_hang_{a:%Y%m%d}_{b:%Y%m%d}.xlsx",
                )
            CAP = 400
            fmt = {"net": "{:,.1f}"}
            if view == "inv":
                tbl = inv_sum.copy()
                tot = {"day": TOTAL_MARK, "invoice": "", "lines": tbl["lines"].sum(), "items": n_item,
                       "inner": tbl["inner"].sum(), "pcs": tbl["pcs"].sum(), "carton": tbl["carton"].sum(),
                       "net": tbl["net"].sum()}
                shown = tbl.head(CAP).copy()
                shown["day"] = shown["day"].dt.strftime("%d/%m/%Y")
                shown = pd.concat([shown, pd.DataFrame([tot])], ignore_index=True)
                headers = {"day": t("det_c_date"), "invoice": t("det_c_inv"),
                           "lines": t("det_c_lines"), "items": t("det_c_items"), "inner": t("det_c_inner"),
                           "pcs": t("det_c_pcs"), "carton": t("det_c_carton"), "net": t("det_c_net")}
                total_rows = len(tbl)
                st.markdown(
                    html_table(shown, headers=headers, fmt=fmt, max_height=560,
                               is_total=lambda r: r.get("day") == TOTAL_MARK),
                    unsafe_allow_html=True,
                )
            else:
                tbl = df[["day", "invoice", "erp", "item", "inner", "pcs", "carton", "net"]].copy()
                total_rows = len(tbl)
                shown = tbl.head(CAP).copy()
                gid, shades, prev, k = [], [], None, 0
                for dv, iv in zip(shown["day"], shown["invoice"]):
                    if (dv, iv) != prev:
                        k += 1
                        prev = (dv, iv)
                    gid.append(k)
                    shades.append("#EFF6FF" if k % 2 else "#FFFFFF")
                shown["day"] = shown["day"].dt.strftime("%d/%m/%Y")
                tot = {"day": TOTAL_MARK, "invoice": "", "erp": "", "item": "",
                       "inner": tbl["inner"].sum(), "pcs": tbl["pcs"].sum(), "carton": tbl["carton"].sum(),
                       "net": tbl["net"].sum()}
                shown = pd.concat([shown, pd.DataFrame([tot])], ignore_index=True)
                headers = {"day": t("det_c_date"), "invoice": t("det_c_inv"),
                           "erp": t("det_c_code"), "item": t("det_c_item"), "inner": t("det_c_inner"),
                           "pcs": t("det_c_pcs"), "carton": t("det_c_carton"), "net": t("det_c_net")}
                merge_cols = ["day", "invoice"]
                st.markdown(
                    html_table_merged(shown, headers, set(merge_cols), gid, shades, fmt),
                    unsafe_allow_html=True,
                )
            if total_rows > CAP:
                st.caption(t("det_capped", a=f"{CAP:,}", b=f"{total_rows:,}"))

        # Dòng hóa đơn trong khoảng ngày đang chọn nhưng mã KHÔNG có trong cột ERP SW CODE -> báo cáo bỏ qua
        miss = det_full[
            (det_full["day"] >= pd.Timestamp(a)) & (det_full["day"] <= pd.Timestamp(b))
            & ~det_full["code"].isin(codes)
        ]
        if len(miss):
            miss = miss.sort_values(["day", "invoice", "item"], ascending=[False, True, True], kind="stable")
            with st.expander(t("det_miss_title", n=f"{len(miss):,}", q=f"{miss['pcs'].sum():,.0f}")):
                st.caption(t("det_miss_hint"))
                mshow = miss.head(300)[["day", "invoice", "code", "item", "pcs"]].copy()
                mshow["day"] = mshow["day"].dt.strftime("%d/%m/%Y")
                mshow = pd.concat([mshow, pd.DataFrame([{
                    "day": TOTAL_MARK, "invoice": "", "code": "", "item": "", "pcs": miss["pcs"].sum()}])],
                    ignore_index=True)
                st.markdown(
                    html_table(mshow, headers={"day": t("det_c_date"), "invoice": t("det_c_inv"),
                                               "code": "ItemCode", "item": t("det_c_item"), "pcs": t("det_c_pcs")},
                               max_height=420, is_total=lambda r: r.get("day") == TOTAL_MARK),
                    unsafe_allow_html=True,
                )
                if len(miss) > 300:
                    st.caption(t("det_capped", a="300", b=f"{len(miss):,}"))


def split_accessory(v) -> list:
    """Tách ô phụ liệu có nhiều tên cách nhau bằng dấu phẩy / chấm phẩy (bỏ qua dấu phẩy nằm trong ngoặc)."""
    txt = "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)
    parts, depth, cur = [], 0, []
    for ch in txt:
        if ch in "([（":
            depth += 1
        elif ch in ")]）":
            depth = max(depth - 1, 0)
        if ch in ",;\n" and depth == 0:
            parts.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    parts.append("".join(cur))
    out = []
    for p_ in parts:
        p_ = " ".join(p_.split())
        if p_ and p_ not in out:
            out.append(p_)
    return out


def accessory_tables(df_calc, basis, unset_label):
    """Tổng hợp theo LABEL và BOX: số lượng cần / đã xuất / còn lại (từng mã hàng không âm).
    basis: 'goc' = ODER gốc tháng này; 'can' = ODER cần xuất (gồm tồn tháng trước).
    LABEL tính theo pcs. BOX tính theo THÙNG = ceil(số pcs / PCS/BOX) của từng mã hàng.
    Trả về (bảng LABEL, bảng BOX, {loại: bảng chi tiết đã tách phụ liệu}, số mã hàng thiếu PCS/BOX)."""
    import numpy as np
    d = df_calc[["MÃ ERP", "TÊN HÀNG", "MÀU SẮC", "LABEL", "BOX", "PCS_BOX",
                 "ODER THÁNG NÀY", "ODER CẦN XUẤT", "THỰC XUẤT"]].copy()
    d["SL_GOC"] = d["ODER THÁNG NÀY"].clip(lower=0)
    d["SL_CAN"] = d["ODER CẦN XUẤT"].clip(lower=0)
    d["SL_TINH"] = d["SL_GOC"] if basis == "goc" else d["SL_CAN"]
    d["CÒN LẠI"] = (d["SL_TINH"] - d["THỰC XUẤT"]).clip(lower=0)
    ppb = d["PCS_BOX"].where(d["PCS_BOX"] > 0)
    d["PPB"] = ppb
    eff = ppb.fillna(1.0)          # thiếu PCS/BOX: tạm coi 1 pcs = 1 thùng (có cảnh báo)
    # Số lượng quy ra THÙNG (làm tròn lên từng mã hàng)
    for src, dst in (("SL_GOC", "TH_GOC"), ("SL_CAN", "TH_CAN"), ("THỰC XUẤT", "TH_XUAT"),
                     ("SL_TINH", "TH_TINH"), ("CÒN LẠI", "TH_CON")):
        d[dst] = np.ceil(d[src] / eff)
    missing = int((ppb.isna() & ((d["SL_TINH"] > 0) | (d["THỰC XUẤT"] > 0)) & (d["BOX"] != "")).sum())

    def group(col, units):
        names = {"goc": "SL_GOC", "can": "SL_CAN", "xuat": "THỰC XUẤT", "tinh": "SL_TINH", "con": "CÒN LẠI"}
        if units == "box":
            names = {"goc": "TH_GOC", "can": "TH_CAN", "xuat": "TH_XUAT", "tinh": "TH_TINH", "con": "TH_CON"}
        ex = d.assign(**{col: d[col].map(lambda v: split_accessory(v) or [unset_label])}).explode(col)
        ex["_k"] = ex[col].astype(str).str.casefold()
        disp = ex.groupby("_k")[col].agg(lambda s_: s_.value_counts().index[0])
        g = ex.groupby("_k").agg(
            items=("MÃ ERP", "count"), goc=(names["goc"], "sum"), can=(names["can"], "sum"),
            xuat=(names["xuat"], "sum"), tinh=(names["tinh"], "sum"), con=(names["con"], "sum"),
        ).reset_index()
        g["name"] = g["_k"].map(disp)
        g["pct"] = (1.0 - g["con"] / g["tinh"].where(g["tinh"] > 0)).clip(0, 1).mul(100).fillna(0.0)
        g = g[(g["tinh"] > 0) | (g["xuat"] > 0)]
        g = g.sort_values(["con", "tinh"], ascending=False).reset_index(drop=True)
        return g[["_k", "name", "items", "goc", "can", "xuat", "tinh", "con", "pct"]], ex

    g_label, ex_label = group("LABEL", "pcs")
    g_box, ex_box = group("BOX", "box")
    return g_label, g_box, {"LABEL": ex_label, "BOX": ex_box}, missing


def build_accessory_xlsx(g_label, g_box, df_calc, basis, m_code, heads):
    """File Excel báo cáo phụ liệu: sheet LABEL (pcs), sheet BOX (thùng), sheet chi tiết từng mã hàng."""
    import numpy as np
    buf = io.BytesIO()

    def fmt_sum(g):
        o = g[["name", "items", "goc", "can", "xuat", "con", "pct"]].copy()
        o["pct"] = o["pct"].round(1)
        o.columns = [heads["name"], heads["items"], heads["goc"], heads["can"], heads["done"], heads["rem"], heads["pct"]]
        return o

    det = df_calc[["MÃ ERP", "TÊN HÀNG", "MÀU SẮC", "LABEL", "BOX", "PCS_BOX", "ODER THÁNG NÀY", "ODER CẦN XUẤT", "THỰC XUẤT"]].copy()
    q = det["ODER THÁNG NÀY"] if basis == "goc" else det["ODER CẦN XUẤT"]
    det["CÒN LẠI (pcs)"] = (q.clip(lower=0) - det["THỰC XUẤT"]).clip(lower=0)
    eff = det["PCS_BOX"].where(det["PCS_BOX"] > 0)
    det["CÒN LẠI (thùng)"] = np.ceil(det["CÒN LẠI (pcs)"] / eff)
    det = det.rename(columns={"PCS_BOX": "PCS/BOX"})
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        fmt_sum(g_label).to_excel(writer, index=False, sheet_name="LABEL (pcs)")
        fmt_sum(g_box).to_excel(writer, index=False, sheet_name="BOX (thùng)")
        det.to_excel(writer, index=False, sheet_name=f"Items_{m_code}"[:31])
        for ws in writer.book.worksheets:
            for col_cells in ws.columns:
                w = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
                ws.column_dimensions[col_cells[0].column_letter].width = min(max(w + 2, 10), 60)
    return buf.getvalue()


def build_yarn_xlsx(yarn_cur_summary, pivot_yarn_display, pivot_headers, m_code, lang):
    """Dựng file Excel báo cáo sợi (cache theo dữ liệu + ngôn ngữ)."""
    yarn_buf = io.BytesIO()
    yarn_export = yarn_cur_summary.rename(columns={
        "LOẠI SỢI": t("yc_type"), "Số mã hàng": t("yc_items"),
        "SL cần sản xuất (pcs)": t("yc_qty"), "SL thực xuất (pcs)": t("yc_shipped"),
        "Sợi cần dùng (kg)": t("yc_need_kg"), "Sợi đã xuất (kg)": t("yc_used_kg"),
        "Sợi còn cần (kg)": t("yc_rem_kg"), "Tỷ trọng (%)": t("yc_share"),
    })
    pivot_export = pivot_yarn_display.copy()
    pivot_export.loc[pivot_export["LOẠI SỢI"] == TOTAL_MARK, "LOẠI SỢI"] = t("total_label")
    pivot_export = pivot_export.rename(columns=pivot_headers)
    with pd.ExcelWriter(yarn_buf, engine="openpyxl") as writer:
        yarn_export.to_excel(writer, index=False, sheet_name=f"Yarn_Detail_{m_code}")
        pivot_export.to_excel(writer, index=False, sheet_name="Monthly_Summary")
    return yarn_buf.getvalue()


# =============================================================================
# CẤU HÌNH THÁNG / NGÀY LỄ
# =============================================================================
# Danh sách tháng được ĐỌC TỰ ĐỘNG từ tiêu đề cột trong file gốc (NOV, DEC, JAN, ...).
# Chèn thêm cột tháng mới vào file gốc là báo cáo tự nhận. Biến này được gán lại sau khi đọc file.
MONTH_ORDER = ["NOV", "DEC", "JAN", "FEB", "MAR"]
MONTH_META = {}  # mã tháng -> (năm, tháng); được gán lại sau khi đọc file

# Chỉ dùng khi file KHÔNG có tên tháng ở dòng tiêu đề (mẫu cũ, vị trí cột cố định)
LEGACY_MONTHS = [
    {"code": "NOV", "year": 2026, "month": 11},
    {"code": "DEC", "year": 2026, "month": 12},
    {"code": "JAN", "year": 2027, "month": 1},
    {"code": "FEB", "year": 2027, "month": 2},
]
MONTH_ABBR = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
_MONTH_RE = re.compile(r"^(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?$")
_THANG_RE = re.compile(r"^(?:THÁNG|THANG|T)\s*0?(\d{1,2})$")

# Các ngày nghỉ lễ chính thức theo Luật Lao động Việt Nam (2026 - 2027)
VN_HOLIDAYS = {
    date(2026, 1, 1),
    date(2026, 4, 26),  # Giỗ Tổ Hùng Vương 2026
    date(2026, 4, 30),
    date(2026, 5, 1),
    date(2026, 9, 2),
    date(2026, 9, 3),
    date(2027, 1, 1),   # Tết Dương lịch 2027
    # Tết Nguyên Đán 2027 (Mùng 1 là 06/02/2027 - 5 ngày nghỉ theo luật)
    date(2027, 2, 5),
    date(2027, 2, 6),
    date(2027, 2, 7),
    date(2027, 2, 8),
    date(2027, 2, 9),
    date(2027, 4, 16),  # Giỗ Tổ Hùng Vương 2027
    date(2027, 4, 30),
    date(2027, 5, 1),
    date(2027, 9, 2),
}


def count_remaining_working_days(year: int, month: int, ref_date: date = None) -> int:
    """Đếm số ngày làm việc từ ngày hiện tại đến hết tháng báo cáo (trừ Chủ Nhật và ngày lễ VN).
    Nếu ngày hiện tại đã qua tháng báo cáo thì trả về 0.
    """
    if ref_date is None:
        ref_date = today_local()
    last_day = date(year, month, calendar.monthrange(year, month)[1])

    if ref_date > last_day:
        return 0

    working_days = 0
    cur = ref_date
    while cur <= last_day:
        if cur.weekday() != 6 and cur not in VN_HOLIDAYS:
            working_days += 1
        cur += timedelta(days=1)
    return working_days


GSHEET_CONFIG_FILE = "gsheet_link.txt"
INVOICE_CONFIG_FILE = "invoice_link.txt"
STOCK_CONFIG_FILE = "stock_link.txt"
DL_TTL = 120    # giây: trong cùng một phiên, file đã tải được giữ 2 phút; MỞ / F5 TRANG luôn tải bản mới nhất


def load_saved_link(path: str) -> str:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return ""


def save_link_to(path: str, url: str):
    try:
        with open(path, "w", encoding="utf-8") as f:
            f.write(url.strip())
    except Exception:
        pass


def canonical_link(ref: str) -> str:
    """'sheet:<id>' / 'drive:<id>' -> link đầy đủ để hiện trong ô nhập."""
    kind, _, fid = ref.partition(":")
    if not fid:
        return ""
    if kind == "sheet":
        return f"https://docs.google.com/spreadsheets/d/{fid}/edit"
    return f"https://drive.google.com/file/d/{fid}/view"


def initial_link(qp_key: str, secret_key: str, path: str) -> str:
    """Link mặc định khi mở app. Ưu tiên link NGƯỜI DÙNG NHẬP GẦN NHẤT (lưu trên máy chủ):
    1) file lưu trên máy chủ - chỉ ghi khi có người THỰC SỰ SỬA link trong ô nhập, nên luôn là bản mới nhất
       (dấu trang / địa chỉ cũ trên máy khác KHÔNG ghi đè được)
    2) tham số trên địa chỉ trang (?gs=... / ?inv=...) - dùng khi máy chủ vừa khởi động lại (file mất)
    3) Secrets của app (Settings > Secrets) - link mặc định cuối cùng."""
    saved = load_saved_link(path)
    if saved:
        return saved
    try:
        v = st.query_params.get(qp_key, "")
        if isinstance(v, list):
            v = v[0] if v else ""
        link = canonical_link(v)
        if link:
            return link
    except Exception:
        pass
    try:
        return str(st.secrets.get(secret_key, "")).strip()
    except Exception:
        return ""


def ref_of(link: str, bare_kind: str = "sheet") -> str:
    r = parse_google_link(link, bare_kind)
    return f"{r[0]}:{r[1]}" if r else ""


def remember_link(qp_key: str, path: str, ref: str, persist: bool = True):
    """Ghi nhớ link: luôn cập nhật địa chỉ trang; chỉ ghi file máy chủ khi người dùng vừa đổi link (persist=True)."""
    if persist:
        save_link_to(path, canonical_link(ref))
    try:
        if st.query_params.get(qp_key, "") != ref:
            st.query_params[qp_key] = ref
    except Exception:
        pass


def parse_google_link(url: str, bare_kind: str = "sheet"):
    """Nhận dạng link Google: ("sheet", id) cho Google Sheets, ("drive", id) cho file lưu trên Drive.
    Dán trực tiếp ID thì coi là loại bare_kind. Không nhận ra -> None."""
    u = (url or "").strip()
    if not u:
        return None
    m = re.search(r"/spreadsheets/d/([\w-]+)", u)
    if m:
        return "sheet", m.group(1)
    m = (re.search(r"drive\.google\.com/file/d/([\w-]+)", u)
         or re.search(r"drive\.google\.com/(?:open|uc)\?(?:[^#\s]*&)?id=([\w-]+)", u)
         or re.search(r"drive\.usercontent\.google\.com/download\?(?:[^#\s]*&)?id=([\w-]+)", u))
    if m:
        return "drive", m.group(1)
    if re.fullmatch(r"[\w-]{20,}", u):
        return bare_kind, u
    return None


_TL = threading.local()


def _http_get(url: str, timeout: int = 40) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = resp.read()
        hdrs = getattr(resp, "headers", None)
        _TL.last_modified = (hdrs.get("Last-Modified", "") if hdrs is not None else "") or ""
        _TL.server_date = (hdrs.get("Date", "") if hdrs is not None else "") or ""
        return data


def _fmt_last_modified(raw: str) -> str:
    """'Thu, 25 Dec 2026 06:43:10 GMT' -> '13:43:10 25/12/2026' (giờ Việt Nam); rỗng nếu máy chủ không gửi."""
    if not raw:
        return ""
    try:
        from email.utils import parsedate_to_datetime
        return parsedate_to_datetime(raw).astimezone(LOCAL_TZ).strftime("%H:%M:%S %d/%m/%Y")
    except Exception:
        return ""


def _looks_html(b: bytes) -> bool:
    return b.lstrip()[:15].lower().startswith((b"<!doctype", b"<html"))


def _download_google(ref: str) -> bytes:
    """ref = 'sheet:<id>' (Google Sheets, xuất xlsx) hoặc 'drive:<id>' (file bất kỳ lưu trên Drive: .xlsx/.csv)."""
    kind, fid = ref.split(":", 1)
    if kind == "sheet":
        data = _http_get(f"https://docs.google.com/spreadsheets/d/{fid}/export?format=xlsx&_cb={int(time.time())}", 25)
        if data[:2] != b"PK":   # Google trả về trang đăng nhập thay vì file xlsx
            raise PermissionError("gsheet_not_shared")
        return data
    data = _http_get(f"https://drive.google.com/uc?export=download&id={fid}&_cb={int(time.time())}")
    if _looks_html(data):       # có thể là trang xác nhận: thử máy chủ tải trực tiếp
        data = _http_get(f"https://drive.usercontent.google.com/download?id={fid}&export=download&confirm=t")
    if _looks_html(data) or not data:
        raise PermissionError("drive_not_shared")
    return data


@st.cache_resource
def _dl_store():
    return {"lock": threading.Lock(), "items": {}}


def get_google_files(refs, force=False):
    """Tải các file Google CHƯA có trong bộ nhớ (hoặc đã quá DL_TTL) SONG SONG; file đã có thì dùng ngay.
    Trả về {ref: (bytes, giờ tải, md5) hoặc Exception}."""
    store, now, out, todo = _dl_store(), time.time(), {}, []
    with store["lock"]:
        for r in dict.fromkeys(refs):
            hit = store["items"].get(r)
            if hit and not force and now - hit[0] < DL_TTL:
                out[r] = hit[1]
            else:
                todo.append(r)

    def job(r):
        try:
            _TL.last_modified = ""
            _TL.server_date = ""
            _t0 = time.time()
            b = _download_google(r)
            with store["lock"]:
                store.setdefault("lm", {})[r] = _fmt_last_modified(getattr(_TL, "last_modified", ""))
                try:
                    from email.utils import parsedate_to_datetime
                    store.setdefault("lm_ts", {})[r] = parsedate_to_datetime(getattr(_TL, "last_modified", "")).timestamp()
                except Exception:
                    pass
                store.setdefault("meta", {})[r] = {
                    "secs": time.time() - _t0, "size": len(b), "md5": hashlib.md5(b).hexdigest()[:8],
                    "server": _fmt_last_modified(getattr(_TL, "server_date", "")),
                }
            return r, (b, now_local().strftime("%H:%M:%S %d/%m/%Y"), hashlib.md5(b).hexdigest())
        except Exception as ex:
            return r, ex

    if todo:
        with ThreadPoolExecutor(max_workers=len(todo)) as pool:
            for r, res in pool.map(job, todo):
                out[r] = res
                if not isinstance(res, Exception):
                    with store["lock"]:
                        store["items"][r] = (time.time(), res)
    return out


def drive_modified(ref) -> str:
    """Giờ sửa file trên Drive (nếu Google trả về), đã đổi sang giờ Việt Nam."""
    return _dl_store().get("lm", {}).get(ref, "")


def drive_age_hours(ref):
    """Số giờ kể từ lần sửa cuối của file trên Drive (None nếu Google không trả thông tin)."""
    ts = _dl_store().get("lm_ts", {}).get(ref)
    return None if ts is None else max(0.0, (time.time() - ts) / 3600)


def drive_meta(ref) -> dict:
    return _dl_store().get("meta", {}).get(ref, {})


def clear_google_cache():
    store = _dl_store()
    with store["lock"]:
        store["items"].clear()


def mask_key(text) -> str:
    """Che key=... nếu có trong thông báo lỗi."""
    return re.sub(r"(key=)[^&\s]+", r"\1***", str(text), flags=re.I)


class InvoiceFormatError(ValueError):
    def __init__(self, missing):
        super().__init__("invoice columns missing: " + ", ".join(missing))
        self.missing = list(missing)


INVOICE_COLS = {"itemcode": "ItemCode", "dateinvoice": "DateInvoice", "pcsqty": "PcsQty"}
STOCK_COLS = {"itemcode": "ItemCode", "endqty": "EndQty"}


@st.cache_data(show_spinner=False)
def parse_stock_bytes(file_bytes: bytes):
    """Đọc báo cáo tồn kho ERP (CSV / Excel): chỉ dùng ItemCode (mã hàng) và EndQty (tồn cuối kỳ).
    Trả về (bảng [code, qty] đã cộng gộp theo mã, số dòng)."""
    if file_bytes[:2] == b"PK":
        raw = pd.read_excel(io.BytesIO(file_bytes), dtype=str).fillna("")
    else:
        try:
            text = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = file_bytes.decode("cp1252", errors="replace")
        raw = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    names = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in raw.columns}
    missing = [label for key, label in STOCK_COLS.items() if key not in names]
    if missing:
        raise InvoiceFormatError(missing)
    st_df = pd.DataFrame({
        "code": raw[names["itemcode"]].map(norm_item_code),
        "qty": pd.to_numeric(raw[names["endqty"]].astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce"),
    })
    st_df = st_df[(st_df["code"] != "") & st_df["qty"].notna()]
    return st_df.groupby("code", as_index=False)["qty"].sum(), int(len(raw))


def stock_for_items(stock_df, df_info):
    """Tồn WH của từng dòng báo cáo = tổng EndQty của các mã trong ô ERP SW CODE (vd '8970;014652' cộng cả hai mã).
    Một mã chỉ thuộc về dòng đầu tiên chứa nó (giống cách tính số xuất). Trả về (Series theo chỉ mục df_info, thống kê)."""
    pairs = (
        pd.DataFrame({"row": df_info.index, "code": df_info["ERP SW CODE"].map(split_item_codes)})
        .explode("code").dropna(subset=["code"]).drop_duplicates("code")
    )
    in_list = stock_df["code"].isin(set(pairs["code"]))
    matched = stock_df[in_list].merge(pairs, on="code")
    per_row = matched.groupby("row")["qty"].sum().reindex(df_info.index).fillna(0.0)
    return per_row, {"matched_items": int(matched["row"].nunique()), "matched_qty": float(matched["qty"].sum())}



def norm_item_code(v) -> str:
    """Chuẩn hoá mã hàng để đối chiếu: bỏ khoảng trắng, đuôi .0 và các số 0 đứng đầu (008899 == 8899)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s_ = str(v).strip().upper()
    if s_ in ("", "NAN", "NONE", "NULL"):
        return ""
    if re.fullmatch(r"\d+\.0+", s_):
        s_ = s_.split(".")[0]
    return s_.lstrip("0") or "0"


@st.cache_data(show_spinner=False)
def parse_invoice_bytes(file_bytes: bytes):
    """Đọc báo cáo hóa đơn xuất hàng của ERP (CSV hoặc Excel). Chỉ dùng 3 cột:
    ItemCode (mã hàng), DateInvoice (ngày xuất), PcsQty (số lượng pcs).
    Trả về (bảng [code, day, qty] đã cộng gộp theo mã + ngày, thống kê)."""
    if file_bytes[:2] == b"PK":
        raw = pd.read_excel(io.BytesIO(file_bytes), dtype=str).fillna("")
    else:
        try:
            text = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = file_bytes.decode("cp1252", errors="replace")
        raw = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    names = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in raw.columns}
    missing = [label for key, label in INVOICE_COLS.items() if key not in names]
    if missing:
        raise InvoiceFormatError(missing)
    inv = pd.DataFrame({
        "code": raw[names["itemcode"]].map(norm_item_code),
        "d_raw": raw[names["dateinvoice"]].astype(str).str.strip(),
        "q_raw": raw[names["pcsqty"]].astype(str).str.replace(",", "", regex=False).str.strip(),
    })
    day = pd.to_datetime(inv["d_raw"], format="%Y%m%d", errors="coerce")
    left = day.isna() & (inv["d_raw"] != "")
    if left.any():
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            day[left] = pd.to_datetime(inv.loc[left, "d_raw"], errors="coerce")
    inv["day"] = day.dt.normalize()
    inv["qty"] = pd.to_numeric(inv["q_raw"], errors="coerce")
    bad = inv["day"].isna() | inv["qty"].isna() | (inv["code"] == "")
    stats = {
        "rows": int(len(inv)),
        "bad_rows": int(bad.sum()),
        "d_min": inv.loc[~bad, "day"].min() if (~bad).any() else None,
        "d_max": inv.loc[~bad, "day"].max() if (~bad).any() else None,
    }
    good = inv.loc[~bad, ["code", "day", "qty"]]
    grouped = good.groupby(["code", "day"], as_index=False)["qty"].sum()
    return grouped, stats


def split_item_codes(v) -> list:
    """Một ô ERP SW CODE có thể chứa nhiều mã ngăn bởi ; , | hoặc khoảng trắng (vd '8970;014652').
    Trả về danh sách mã đã chuẩn hoá, không trùng, giữ thứ tự."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return []
    out = []
    for part in re.split(r"[;,|\s]+", str(v)):
        c = norm_item_code(part)
        if c and c not in out:
            out.append(c)
    return out


def build_daily_from_invoices(grouped, df_info):
    """Ghép số xuất theo ItemCode (so với ERP SW CODE) và ngày DateInvoice vào đúng dòng của df_info.
    Trả về (df_daily: mỗi cột là một ngày yyyy-mm-dd, cùng chỉ mục với df_info, thống kê)."""
    # Mỗi dòng báo cáo có thể có nhiều mã (8970;014652): số xuất của dòng = TỔNG PcsQty của tất cả các mã đó.
    pairs = (
        pd.DataFrame({"row": df_info.index, "code": df_info["ERP SW CODE"].map(split_item_codes)})
        .explode("code")
        .dropna(subset=["code"])
        .drop_duplicates("code")                  # một mã chỉ thuộc về dòng đầu tiên chứa nó
    )
    in_list = grouped["code"].isin(set(pairs["code"]))
    matched = grouped[in_list].merge(pairs, on="code")
    if matched.empty:
        daily = pd.DataFrame(index=df_info.index)
    else:
        pv = matched.assign(day=matched["day"].dt.strftime("%Y-%m-%d")).pivot_table(
            index="row", columns="day", values="qty", aggfunc="sum", fill_value=0.0
        )
        pv = pv.reindex(sorted(pv.columns), axis=1)
        daily = pv.reindex(df_info.index).fillna(0.0)
    un = grouped[~in_list]
    stats = {
        "matched_items": int(matched["row"].nunique()),   # số dòng báo cáo có số xuất
        "matched_pcs": float(matched["qty"].sum()),
        "unmatched_items": int(un["code"].nunique()),
        "unmatched_pcs": float(un["qty"].sum()),
    }
    return daily, stats


def parse_csv_raw(file_bytes: bytes) -> pd.DataFrame:
    """Đọc CSV (UTF-8, có/không BOM) thành lưới thô giống cách đọc Excel (header=None)."""
    try:
        text = file_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = file_bytes.decode("utf-8", errors="replace")
    rows = list(csv.reader(io.StringIO(text)))
    width = max((len(r) for r in rows), default=0)
    grid = [
        [(c if c.strip() != "" else None) for c in r] + [None] * (width - len(r))
        for r in rows
    ]
    return pd.DataFrame(grid, dtype=object)


@st.cache_data
def get_sheet_names_from_bytes(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return xls.sheet_names


def parse_month_cell(v):
    """Nhận ra ô tiêu đề là tên tháng (NOV, Dec, MARCH, 'THÁNG 3', 'T3'...). Trả về số tháng 1-12 hoặc None."""
    if v is None or isinstance(v, (datetime, date)):
        return None
    if isinstance(v, float) and pd.isna(v):
        return None
    txt = str(v).strip().upper()
    m = _MONTH_RE.match(txt)
    if m:
        return MONTH_ABBR.index(m.group(1)) + 1
    m = _THANG_RE.match(txt)
    if m and 1 <= int(m.group(1)) <= 12:
        return int(m.group(1))
    return None


def detect_month_blocks(raw_df):
    """Tìm khối cột ORDER theo tháng và khối cột XUẤT HÀNG theo tháng từ dòng tiêu đề (dòng 3).
    Hai khối có thể nằm sát nhau, nên tách bằng: (1) nhãn nhóm ở dòng 2 đổi (vd 'ODER THEO THÁNG' ->
    'BÁO CÁO XUẤT HÀNG THEO THÁNG'), hoặc (2) tên tháng lặp lại (NOV xuất hiện lần nữa).
    Chèn thêm cột tháng vào khối nào thì khối đó dài ra.
    Trả về (order_run, export_run), mỗi phần tử là (chỉ_số_cột, số_tháng); None nếu không nhận ra."""
    hdr = raw_df.iloc[2]
    grp = raw_df.iloc[1] if raw_df.shape[0] > 1 else None

    def label_at(i):
        if grp is None:
            return ""
        v = grp.iloc[i]
        return "" if (v is None or (isinstance(v, float) and pd.isna(v))) else str(v).strip().upper()

    runs, cur, cur_label = [], [], ""
    for i in range(4, raw_df.shape[1]):
        mn = parse_month_cell(hdr.iloc[i])
        if not mn:
            if cur:
                runs.append(cur)
                cur, cur_label = [], ""
            continue
        lbl = label_at(i)
        if cur and ((lbl and cur_label and lbl != cur_label) or mn in {m for _, m in cur}):
            runs.append(cur)
            cur, cur_label = [], ""
        if not cur:
            cur_label = lbl
        elif not cur_label:
            cur_label = lbl   # cột chèn thêm ở đầu khối có thể chưa có nhãn nhóm
        cur.append((i, mn))
    if cur:
        runs.append(cur)
    if not runs:
        return None
    return runs[0], (runs[1] if len(runs) > 1 else [])


def assign_years(month_nums, ref_date):
    """Suy ra năm của từng tháng: sang tháng nhỏ hơn hoặc bằng tháng trước (DEC -> JAN) thì tăng 1 năm.
    Năm bắt đầu được chọn sao cho dải tháng chứa tháng hiện tại (hoặc gần tháng hiện tại nhất)."""
    ref_i = ref_date.year * 12 + ref_date.month - 1
    best = None
    for y0 in (ref_date.year - 1, ref_date.year, ref_date.year + 1):
        years = [y0]
        for k in range(1, len(month_nums)):
            years.append(years[-1] + (1 if month_nums[k] <= month_nums[k - 1] else 0))
        first_i = years[0] * 12 + month_nums[0] - 1
        last_i = years[-1] * 12 + month_nums[-1] - 1
        dist = 0 if first_i <= ref_i <= last_i else min(abs(ref_i - first_i), abs(ref_i - last_i))
        key = (dist, abs(ref_i - first_i))
        if best is None or key < best[0]:
            best = (key, years)
    return best[1]


@st.cache_data
def load_and_clean_data(file_bytes: bytes, sheet_name: str, is_csv: bool = False, ref_day: str = ""):
    if is_csv:
        raw_df = parse_csv_raw(file_bytes)
    else:
        raw_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=None)
    header_row2 = raw_df.iloc[2]
    data = raw_df.iloc[3:].copy()

    # ---- Khối tháng: tự phát hiện từ tiêu đề; không có thì dùng bố cục cũ (vị trí cột cố định) ----
    blocks = detect_month_blocks(raw_df)
    if blocks is not None:
        order_run, export_run = blocks
        export_by_month = {}
        for ci, mn in export_run:
            export_by_month.setdefault(mn, ci)
        month_defs = [
            {"month": mn, "order_col": ci, "export_col": export_by_month.get(mn)}
            for ci, mn in order_run
        ]
    else:
        month_defs = [
            {"month": m["month"], "order_col": 8 + k, "export_col": 12 + k, "year": m["year"], "code": m["code"]}
            for k, m in enumerate(LEGACY_MONTHS)
        ]

    # Năm của từng tháng suy ra từ ngày hôm nay (số xuất hàng nay lấy từ ERP, không đọc cột xuất nhập tay)
    if blocks is not None:
        ref = pd.Timestamp(ref_day) if ref_day else pd.Timestamp(today_local())
        years = assign_years([m["month"] for m in month_defs], ref)
        used = set()
        for m, y in zip(month_defs, years):
            code = MONTH_ABBR[m["month"] - 1]
            if code in used:
                code = f"{code}{y % 100:02d}"
            used.add(code)
            m["year"], m["code"] = y, code

    fixed_cols = {
        0: "ERP SW CODE", 1: "New ERP Code", 2: "Item Name", 3: "Color",
        4: "Weight (kg/pcs)", 5: "Fabric Weight", 6: "Yarn", 7: "REMAIN_INIT",
    }
    df_info = data.iloc[:, :8].rename(columns=fixed_cols).copy()
    for m in month_defs:
        df_info[f"Order_{m['code']}"] = data.iloc[:, m["order_col"]]
    df_info["Item Name"] = df_info["Item Name"].ffill()

    valid_mask = df_info["ERP SW CODE"].notna() | df_info["New ERP Code"].notna()
    df_info = df_info[valid_mask].reset_index(drop=True)

    # Tự động tìm cột "QUY TRÌNH ĐẶC BIỆT" / "QUY TRÌNH ĐẶT BIỆT" ở bất kỳ vị trí cột nào
    special_col_idx = None
    for col_i in range(raw_df.shape[1]):
        for r_i in range(min(3, raw_df.shape[0])):
            val = str(raw_df.iloc[r_i, col_i]).strip().upper()
            if "QUY TRÌNH" in val or "QUY TRINH" in val:
                special_col_idx = col_i
                break
        if special_col_idx is not None:
            break

    if special_col_idx is not None:
        df_info["QUY TRÌNH ĐẶC BIỆT"] = (
            data.loc[valid_mask].iloc[:, special_col_idx]
            .fillna("")
            .astype(str)
            .str.strip()
            .reset_index(drop=True)
        )
        has_special_col = True
    else:
        df_info["QUY TRÌNH ĐẶC BIỆT"] = ""
        has_special_col = False

    # Cột phụ liệu LABEL / BOX / PCS/BOX (tìm theo tiêu đề ở 3 dòng đầu; không có thì để trống)
    def _find_hdr_col(*names):
        want = {re.sub(r"\s+", "", n.upper()) for n in names}
        for col_i in range(raw_df.shape[1]):
            for r_i in range(min(3, raw_df.shape[0])):
                v = raw_df.iloc[r_i, col_i]
                if isinstance(v, str) and re.sub(r"\s+", "", v.upper()) in want:
                    return col_i
        return None

    def _col_text(ci):
        return data.loc[valid_mask].iloc[:, ci].fillna("").astype(str).str.strip().reset_index(drop=True)

    _ci = _find_hdr_col("LABEL")
    df_info["LABEL"] = "" if _ci is None else _col_text(_ci)
    _ci = _find_hdr_col("BOX NAME")
    if _ci is None:
        _ci = _find_hdr_col("BOX")
    df_info["BOX"] = "" if _ci is None else _col_text(_ci)
    _ci = _find_hdr_col("PCS/BOX", "PCS / BOX", "PCSPERBOX")
    df_info["PCS_BOX"] = (
        float("nan") if _ci is None
        else pd.to_numeric(data.loc[valid_mask].iloc[:, _ci].reset_index(drop=True), errors="coerce")
    )

    num_cols = ["Weight (kg/pcs)", "Fabric Weight", "REMAIN_INIT"]
    for m in month_defs:
        num_cols.append(f"Order_{m['code']}")
    for col in num_cols:
        df_info[col] = pd.to_numeric(df_info[col], errors="coerce").fillna(0)

    df_info["ERP SW CODE"] = (
        df_info["ERP SW CODE"].astype(str).str.strip().str.replace(r"\.0(?=$|[;,|\s])", "", regex=True)
    )
    df_info["New ERP Code"] = df_info["New ERP Code"].astype(str)
    df_info["Item Name"] = df_info["Item Name"].fillna("N/A").astype(str)
    df_info["Color"] = df_info["Color"].fillna("N/A").astype(str)
    df_info["Yarn"] = (
        df_info["Yarn"].fillna("N/A").astype(str).str.strip().str.upper()
    )

    months = [{"code": m["code"], "year": m["year"], "month": m["month"]} for m in month_defs]
    return df_info, has_special_col, months


def compute_monthly_metrics(df_info, df_daily, m_code, selected_date_cols=None):
    """Tính toán đồng bộ:
    - ODER REMAIN THÁNG TRƯỚC: lũy kế từ REMAIN + Order tháng trước - Thực xuất tháng trước
    - ODER CẦN XUẤT = ODER THÁNG NÀY + ODER REMAIN THÁNG TRƯỚC
    - REMAIN = ODER CẦN XUẤT - THỰC XUẤT
    - Tỷ lệ % = 1 - (REMAIN / ODER THÁNG NÀY):
        + Nếu ODER THÁNG NÀY == 0 hoặc giá trị <= 0 -> hiển thị "-"
        + Nếu giá trị > 0 -> hiển thị dạng %
    """
    df_calc = df_info.copy()
    prev_balance = df_calc["REMAIN_INIT"].copy()

    # Thực xuất của từng tháng = tổng số lượng các hóa đơn ERP có DateInvoice trong tháng đó (df_daily).
    daily_idx = pd.to_datetime(pd.Index(df_daily.columns)) if len(df_daily.columns) else None
    _zero = pd.Series(0.0, index=df_calc.index)

    def month_export(code):
        ym = MONTH_META.get(code)
        if ym is not None and daily_idx is not None:
            cols = df_daily.columns[(daily_idx.year == ym[0]) & (daily_idx.month == ym[1])]
            if len(cols):
                return df_daily[list(cols)].sum(axis=1)
        return _zero

    target_idx = MONTH_ORDER.index(m_code)
    for prev_m in MONTH_ORDER[:target_idx]:
        prev_balance = (
            prev_balance
            + df_calc[f"Order_{prev_m}"]
            - month_export(prev_m)
        )

    df_calc["MÃ ERP"] = df_calc["ERP SW CODE"]
    df_calc["TÊN HÀNG"] = df_calc["Item Name"]
    df_calc["MÀU SẮC"] = df_calc["Color"]
    df_calc["ODER REMAIN THÁNG TRƯỚC"] = prev_balance
    df_calc["ODER THÁNG NÀY"] = df_calc[f"Order_{m_code}"]
    df_calc["ODER CẦN XUẤT"] = (
        df_calc["ODER THÁNG NÀY"] + df_calc["ODER REMAIN THÁNG TRƯỚC"]
    )

    if selected_date_cols is None:
        # Không chọn khoảng ngày -> tính cả tháng
        df_calc["THỰC XUẤT"] = month_export(m_code)
    elif len(selected_date_cols) == 0:
        # Khoảng ngày được chọn không có hóa đơn -> chưa xuất gì
        df_calc["THỰC XUẤT"] = 0.0
    else:
        df_calc["THỰC XUẤT"] = df_daily[selected_date_cols].sum(axis=1)

    df_calc["REMAIN"] = df_calc["ODER CẦN XUẤT"] - df_calc["THỰC XUẤT"]

    ord_vals = df_calc["ODER THÁNG NÀY"].tolist()
    rem_vals = df_calc["REMAIN"].tolist()
    pct_vals = [
        float("nan") if o == 0 else round((1.0 - (r / o)) * 100.0, 1)
        for o, r in zip(ord_vals, rem_vals)
    ]
    df_calc["PCT_NUM"] = pd.Series(pct_vals, index=df_calc.index, dtype="float64")
    df_calc["Tỷ lệ %"] = [f"{v:.1f}%" if v > 0 else "-" for v in pct_vals]  # NaN > 0 là False -> "-"
    return df_calc


@st.cache_data(show_spinner=False, max_entries=4)
def build_daily_cached(data_key, _df_info, _grouped):
    return build_daily_from_invoices(_grouped, _df_info)


@st.cache_data(show_spinner=False, max_entries=96)
def metrics_cached(data_key, m_code, cols, _df_info, _df_daily):
    """compute_monthly_metrics có bộ nhớ đệm. cols = tuple các cột ngày được chọn, hoặc None = cả tháng."""
    return compute_monthly_metrics(_df_info, _df_daily, m_code, None if cols is None else list(cols))


@st.cache_data(show_spinner=False, max_entries=32)
def monthly_yarn_table(data_key, qty_basis, weight_col, items_t, yarns_t, _df_info, _df_daily):
    """Nhu cầu sợi (kg) theo từng loại sợi và từng tháng."""
    mask = pd.Series(True, index=_df_info.index)
    if items_t:
        mask &= _df_info["Item Name"].isin(items_t)
    if yarns_t:
        mask &= _df_info["Yarn"].isin(yarns_t)
    recs = []
    for m in MONTH_ORDER:
        df_m = metrics_cached(data_key, m, None, _df_info, _df_daily)[mask]
        q = df_m["ODER CẦN XUẤT"] if qty_basis == "need" else df_m["ODER THÁNG NÀY"]
        kg = (q.clip(lower=0) * df_m[weight_col]).groupby(df_m["Yarn"]).sum()
        recs += [{"LOẠI SỢI": y, "THÁNG": m, "Sợi cần dùng (kg)": round(v, 1)} for y, v in kg.items()]
    return pd.DataFrame(recs)


# =============================================================================
# SIDEBAR: NGÔN NGỮ + NGUỒN DỮ LIỆU
# =============================================================================
st.sidebar.header("Ngôn ngữ / Language / 언어")
lang_code = st.sidebar.radio(
    "lang",
    options=list(LANGS.keys()),
    format_func=lambda k: LANGS[k],
    horizontal=True,
    label_visibility="collapsed",
    key="lang_code",
)
LANG = lang_code

# Link + trạng thái kết nối được GOM vào 1 khung thu gọn (mặc định ẩn; tự mở nếu chưa có link nào)
SRC_LABEL = {"gs": "src_gs", "file": "src_xlsx"}
default_url = initial_link("gs", "GSHEET_LINK", GSHEET_CONFIG_FILE)
_inv_saved = initial_link("inv", "INVOICE_LINK", INVOICE_CONFIG_FILE)
_stk_saved = initial_link("stk", "STOCK_LINK", STOCK_CONFIG_FILE)
src_exp = st.sidebar.expander(t("src_exp_title"), expanded=not (default_url and _inv_saved))
with src_exp:
    st.markdown(f"**{t('src_header')}**")
    data_source = st.radio(
        "src",
        options=["gs", "file"],
        format_func=lambda k: t(SRC_LABEL[k]),
        index=0,
        label_visibility="collapsed",
    )
    gsheet_url, uploaded_file = "", None
    if data_source == "gs":
        gsheet_url = st.text_input(
            t("gs_link"), value=default_url,
            placeholder="https://docs.google.com/spreadsheets/d/...", help=t("gs_help"),
        )
    else:
        uploaded_file = st.file_uploader(t("upload_label"), type=["xlsx", "csv"])
    st.markdown(f"**{t('ship_header')}**")
    inv_link = st.text_input(
        t("ship_drive_link"), value=_inv_saved,
        placeholder="https://drive.google.com/file/d/.../view", help=t("ship_drive_help"),
    )
    stock_link = st.text_input(
        t("stock_link"), value=_stk_saved,
        placeholder="https://drive.google.com/file/d/.../view", help=t("stock_help"),
    )
    info_main = st.container()      # dòng trạng thái kết nối (ẩn trong khung này)
    info_inv = st.container()
    box_diag = st.container()       # thông tin kiểm tra nguồn dữ liệu
box_main = st.sidebar.container()      # cảnh báo/lỗi + chọn sheet (luôn hiện)
box_inv = st.sidebar.container()       # cảnh báo/lỗi file hóa đơn (luôn hiện)
if st.sidebar.button(t("btn_refresh"), key="refresh_all", **STRETCH_BTN):
    clear_google_cache()
    st.rerun()

# Link -> tham chiếu file; tự lưu link khi đổi
main_ref = inv_ref = None
if gsheet_url.strip():
    _r = parse_google_link(gsheet_url, "sheet")
    if _r:
        main_ref = f"{_r[0]}:{_r[1]}"
        remember_link("gs", GSHEET_CONFIG_FILE, main_ref, persist=(main_ref != ref_of(default_url, "sheet")))
    else:
        box_main.warning(t("warn_link"))
if inv_link.strip():
    _r = parse_google_link(inv_link, "drive")
    if _r:
        inv_ref = f"{_r[0]}:{_r[1]}"
        remember_link("inv", INVOICE_CONFIG_FILE, inv_ref, persist=(inv_ref != ref_of(_inv_saved, "drive")))
    else:
        box_inv.warning(t("ship_drive_bad_link"))
stk_ref = None
if stock_link.strip():
    _r = parse_google_link(stock_link, "drive")
    if _r:
        stk_ref = f"{_r[0]}:{_r[1]}"
        remember_link("stk", STOCK_CONFIG_FILE, stk_ref, persist=(stk_ref != ref_of(_stk_saved, "drive")))
    else:
        box_inv.warning(t("ship_drive_bad_link"))

# Tải SONG SONG cả hai file (chỉ lần đầu hoặc sau khi bấm "Làm mới"; các thao tác sau dùng bộ nhớ đệm)
refs = [r for r in (main_ref, inv_ref, stk_ref) if r]
fetched = {}
if refs:
    _first_load = not st.session_state.get("_synced_once")      # phiên mới (mở / F5 trang) -> luôn tải bản mới nhất
    st.session_state["_synced_once"] = True
    with st.spinner(t("syncing")):
        fetched = get_google_files(refs, force=_first_load)


def _google_error(box, err):
    if isinstance(err, PermissionError):
        box.error(t("err_perm_drive" if "drive" in str(err) else "err_perm"))
    elif isinstance(err, urllib.error.HTTPError):
        box.error(t("err_http", code=err.code))
    else:
        box.error(t("err_load", ex=mask_key(err)))


file_bytes, last_updated_str, is_csv, main_md5 = None, "", False, ""
if main_ref:
    if isinstance(fetched[main_ref], Exception):
        _google_error(box_main, fetched[main_ref])
    else:
        file_bytes, last_updated_str, main_md5 = fetched[main_ref]
        is_csv = not file_bytes.startswith(b"PK")     # file trên Drive có thể là .csv
        info_main.caption(t("connected", t=last_updated_str))
elif uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    is_csv = uploaded_file.name.lower().endswith(".csv")
    last_updated_str = now_local().strftime("%H:%M:%S %d/%m/%Y")
    main_md5 = hashlib.md5(file_bytes).hexdigest()

inv_bytes, inv_updated, inv_md5 = None, "", ""
if inv_ref:
    if isinstance(fetched[inv_ref], Exception):
        _google_error(box_inv, fetched[inv_ref])
    else:
        inv_bytes, inv_updated, inv_md5 = fetched[inv_ref]
        info_inv.caption(t("ship_connected_drive", t=inv_updated))
        _mod = drive_modified(inv_ref)
        if _mod:
            info_inv.caption(t("ship_drive_mod", t=_mod))
            _age = drive_age_hours(inv_ref)
            if _age is not None and _age >= 3:
                box_inv.warning(t("ship_drive_old", h=f"{_age:.0f}"))

stk_bytes, stk_updated, stk_md5 = None, "", ""
if stk_ref:
    if isinstance(fetched[stk_ref], Exception):
        _google_error(box_inv, fetched[stk_ref])
    else:
        stk_bytes, stk_updated, stk_md5 = fetched[stk_ref]
        info_inv.caption(t("stock_connected", t=stk_updated))


def _diag_line(label, ref, fetched_at, nbytes):
    m = drive_meta(ref)
    parts = [f"**{label}**", f"{t('diag_fetched')}: {fetched_at}", f"{nbytes / 1024:,.0f} KB", f"md5 {m.get('md5', '?')}"]
    if m.get("secs") is not None:
        parts.append(f"{m['secs']:.1f}s")
    if drive_modified(ref):
        parts.append(f"{t('diag_modified')}: {drive_modified(ref)}")
    if m.get("server"):
        parts.append(f"{t('diag_server')}: {m['server']}")
    return " • ".join(parts)


if file_bytes is not None or inv_bytes is not None or stk_bytes is not None:
    with box_diag:
        st.markdown(f"**{t('diag_title')}**")
        if file_bytes is not None and main_ref:
            st.caption(_diag_line(t("diag_main"), main_ref, last_updated_str, len(file_bytes)))
        if inv_bytes is not None and inv_ref:
            st.caption(_diag_line(t("diag_inv"), inv_ref, inv_updated, len(inv_bytes)))
        if stk_bytes is not None and stk_ref:
            st.caption(_diag_line(t("diag_stock"), stk_ref, stk_updated, len(stk_bytes)))
        st.caption(t("diag_hint"))

if file_bytes is not None:
    if is_csv:
        selected_sheet = "CSV"  # CSV chỉ có một bảng
    else:
        try:
            sheet_names = get_sheet_names_from_bytes(file_bytes)
        except Exception as ex:
            st.error(t("err_format", ex=mask_key(ex)))
            st.stop()
        selected_sheet = box_main.selectbox(t("sheet_label"), sheet_names)

    try:
        df_info, has_special_col, months = load_and_clean_data(
            file_bytes, selected_sheet, is_csv, today_local().isoformat()
        )
    except Exception as ex:
        st.error(t("err_format", ex=mask_key(ex)))
        st.stop()
    if df_info.empty:
        st.warning(t("err_empty"))
        st.stop()

    # Danh sách tháng lấy từ file gốc (tự thêm khi chèn cột tháng mới)
    MONTH_ORDER = [m["code"] for m in months]
    MONTH_META = {m["code"]: (m["year"], m["month"]) for m in months}
    # Khoá bộ nhớ đệm: đổi file gốc / file hóa đơn / sheet / ngày hôm nay thì tính lại
    data_key = f"{main_md5}|{selected_sheet}|{inv_md5}|{stk_md5}|{today_local().isoformat()}"

    # --- TỒN KHO WH: ItemCode (so với ERP SW CODE) · EndQty từ file tồn kho ERP ---
    has_stock = False
    df_info["TỒN WH"] = 0.0
    if stk_bytes is not None:
        try:
            _stock_df, _stock_rows = parse_stock_bytes(stk_bytes)
        except InvoiceFormatError as ie:
            box_inv.error(t("stock_missing", cols=", ".join(ie.missing)))
        except Exception as ex:
            box_inv.error(t("err_format", ex=mask_key(ex)))
        else:
            df_info["TỒN WH"], _stk_stats = stock_for_items(_stock_df, df_info)
            has_stock = True
            info_inv.caption(t("stock_loaded", rows=f"{_stock_rows:,}", n=_stk_stats["matched_items"],
                               q=f"{_stk_stats['matched_qty']:,.0f}"))

    # --- SỐ XUẤT HÀNG: ItemCode · DateInvoice · PcsQty từ file hóa đơn ERP ---
    df_daily = pd.DataFrame(index=df_info.index)   # cột = ngày xuất (yyyy-mm-dd), dòng = từng mã hàng
    if inv_bytes is not None:
        try:
            inv_grouped, inv_stats = parse_invoice_bytes(inv_bytes)
        except InvoiceFormatError as ie:
            box_inv.error(t("ship_missing", cols=", ".join(ie.missing)))
        except Exception as ex:
            box_inv.error(t("err_format", ex=mask_key(ex)))
        else:
            df_daily, ship_stats = build_daily_cached(data_key, df_info, inv_grouped)
            if inv_stats["d_min"] is not None:
                info_inv.caption(t(
                    "ship_loaded", rows=f"{inv_stats['rows']:,}",
                    a=inv_stats["d_min"].strftime("%d/%m/%Y"), b=inv_stats["d_max"].strftime("%d/%m/%Y"),
                    n=ship_stats["matched_items"], q=f"{ship_stats['matched_pcs']:,.0f}",
                ))
            _td = pd.Timestamp(today_local())
            _n_td = int((inv_grouped["day"] == _td).sum())
            _lbl_td = _td.strftime("%d/%m/%Y")
            if _n_td == 0:
                box_inv.warning(t("ship_today_none", d=_lbl_td))
            else:
                _col_td = _td.strftime("%Y-%m-%d")
                _q_td = float(df_daily[_col_td].sum()) if _col_td in df_daily.columns else 0.0
                info_inv.caption(t("ship_today", d=_lbl_td, n=_n_td, q=f"{_q_td:,.0f}"))
            if ship_stats["unmatched_items"]:
                info_inv.caption(t("ship_unmatched", n=ship_stats["unmatched_items"], q=f"{ship_stats['unmatched_pcs']:,.0f}"))
            if inv_stats["bad_rows"]:
                info_inv.caption(t("ship_bad_rows", n=inv_stats["bad_rows"]))
    elif not inv_ref:
        box_inv.info(t("ship_none"))

    # --- SIDEBAR: CHỌN THÁNG & NGÀY BÁO CÁO ---
    st.sidebar.header(t("period_header"))
    month_cfg = {f"{m['code']} ({m['month']:02d}/{m['year']})": m for m in months}
    month_labels = list(month_cfg.keys())
    today_dt = today_local()
    default_month_idx = 0
    for idx_m, lbl_m in enumerate(month_labels):
        cfg_m = month_cfg[lbl_m]
        if cfg_m["year"] == today_dt.year and cfg_m["month"] == today_dt.month:
            default_month_idx = idx_m
            break
    else:
        # hôm nay không nằm trong danh sách: chọn tháng gần nhất
        if (today_dt.year, today_dt.month) > (months[-1]["year"], months[-1]["month"]):
            default_month_idx = len(month_labels) - 1

    selected_month_label = st.sidebar.selectbox(
        t("month_label"), month_labels, index=default_month_idx
    )
    m_cfg = month_cfg[selected_month_label]
    m_code = m_cfg["code"]
    m_year = m_cfg["year"]
    m_num = m_cfg["month"]

    _daily_idx = pd.to_datetime(pd.Index(df_daily.columns))
    _in_month = (_daily_idx.year == m_year) & (_daily_idx.month == m_num)
    month_date_cols = list(df_daily.columns[_in_month])
    month_dates = [d.date() for d in _daily_idx[_in_month]]

    if month_date_cols:
        min_d, max_d = min(month_dates), max(month_dates)
        _m_first = date(m_year, m_num, 1)
        _m_last = date(m_year, m_num, calendar.monthrange(m_year, m_num)[1])
        _today = today_local()
        # mặc định "đến ngày" = ngày xuất cuối cùng, nhưng nếu hôm nay (cùng tháng) muộn hơn thì lấy hôm nay
        end_default = _today if (max_d < _today <= _m_last) else max_d
        start_d = st.sidebar.date_input(
            t("date_from"), value=min_d, min_value=_m_first, max_value=_m_last
        )
        end_d = st.sidebar.date_input(
            t("date_to"), value=end_default, min_value=_m_first, max_value=_m_last
        )
        if start_d > end_d:
            start_d, end_d = end_d, start_d

        selected_date_cols = [
            col for col, d in zip(month_date_cols, month_dates) if start_d <= d <= end_d
        ]
    else:
        start_d, end_d = None, None
        selected_date_cols = []  # chưa có hóa đơn trong tháng -> thực xuất = 0
        st.sidebar.info(t("no_daily", m=m_code))

    # Tính dữ liệu cho tháng đang chọn
    df_calc = metrics_cached(data_key, m_code, tuple(selected_date_cols), df_info, df_daily)

    # --- SIDEBAR: BỘ LỌC SẢN PHẨM ---
    st.sidebar.header(t("filter_header"))
    items = sorted(df_calc["TÊN HÀNG"].dropna().unique())
    selected_items = st.sidebar.multiselect(
        t("f_items"), items, placeholder=t("f_items_ph"),
    )

    st.sidebar.markdown(f"**{t('f_need')}**")
    need_filter_mode = st.sidebar.selectbox(
        t("need_cond"),
        options=["all", "pos", "neg", "range"],
        format_func=lambda k: t(f"need_{k}"),
        label_visibility="collapsed",
    )

    need_min_data = int(df_calc["ODER CẦN XUẤT"].min())
    need_max_data = int(df_calc["ODER CẦN XUẤT"].max())
    need_from, need_to = need_min_data, need_max_data
    if need_filter_mode == "range":
        nc1, nc2 = st.sidebar.columns(2)
        need_from = nc1.number_input(t("from_pcs"), value=0, step=100)
        need_to = nc2.number_input(t("to_pcs"), value=max(need_max_data, 0), step=100)
        if need_from > need_to:
            need_from, need_to = need_to, need_from

    # Áp dụng bộ lọc cho Báo cáo Xuất hàng
    mask = pd.Series(True, index=df_calc.index)
    if selected_items:
        mask &= df_calc["TÊN HÀNG"].isin(selected_items)

    if need_filter_mode == "pos":
        mask &= df_calc["ODER CẦN XUẤT"] > 0
    elif need_filter_mode == "neg":
        mask &= df_calc["ODER CẦN XUẤT"] <= 0
    elif need_filter_mode == "range":
        mask &= (df_calc["ODER CẦN XUẤT"] >= need_from) & (
            df_calc["ODER CẦN XUẤT"] <= need_to
        )

    df_view = df_calc[mask].copy().reset_index(drop=True)

    period_text = (
        f"{start_d.strftime('%d/%m/%Y')} → {end_d.strftime('%d/%m/%Y')}"
        if start_d and end_d
        else m_code
    )

    # =========================================================================
    # HEADER BANNER CHÍNH
    # =========================================================================
    st.markdown(
        f'<div class="dashboard-header">{LOGO_HTML}'
        f'<div><div class="dashboard-title">{t("header_title")}</div>'
        f'<div class="dashboard-subtitle">{t("header_sub")}</div></div>'
        f'<div class="period-badge">{t("period_badge", m=selected_month_label, p=period_text)}</div>'
        + (f'<div class="updated-note">{t("data_updated", t=last_updated_str)}</div>' if last_updated_str else "")
        + (f'<div class="updated-note">{t("ship_updated", t=inv_updated)}</div>' if inv_updated else "")
        + "</div>",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # TABS CHUYỂN ĐỔI GIỮA 2 BÁO CÁO
    # =========================================================================
    tab_export, tab_detail, tab_yarn, tab_acc = st.tabs(
        [t("tab_export"), t("tab_detail"), t("tab_yarn"), t("tab_acc")]
    )

    # =========================================================================
    # TAB 1: BÁO CÁO XUẤT HÀNG
    # =========================================================================
    with tab_export:
        total_order_m = df_view["ODER THÁNG NÀY"].sum()
        total_need = df_view["ODER CẦN XUẤT"].sum()
        total_exp = df_view["THỰC XUẤT"].sum()

        # REMAIN TỔNG: chỉ cộng các giá trị dương (loại bỏ giá trị âm)
        df_rem_pos = df_view[df_view["REMAIN"] > 0]
        total_rem_pos = df_rem_pos["REMAIN"].sum()
        if total_order_m != 0:
            raw_total_pct = round((1.0 - (total_rem_pos / total_order_m)) * 100.0, 1)
            total_pct_str = f"{raw_total_pct:.1f}%" if raw_total_pct > 0 else "-"
        else:
            total_pct_str = "-"
        total_missing = max(total_rem_pos, 0)

        # 3 chỉ số ODER REMAIN (> 0)
        order_remain_qty = total_rem_pos
        order_remain_kg = (df_rem_pos["REMAIN"] * df_rem_pos["Weight (kg/pcs)"]).sum()
        cont_remain = order_remain_kg / 6000.0

        top_left, top_right = st.columns([2.35, 1.15], gap="medium")

        with top_left:
            st.markdown(
                f'<div class="section-kicker">{t("kick_overview", m=m_code)}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            k1, k2, k3, k4 = st.columns(4, gap="small")
            with k1:
                render_kpi_card(
                    t("kpi_need"), f"{int(total_need):,}", "pcs", "blue",
                    t("kpi_need_sub", n=f"{int(total_order_m):,}"),
                )
            with k2:
                render_kpi_card(
                    t("kpi_exp"), f"{int(total_exp):,}", "pcs", "green",
                    t("kpi_exp_sub", p=period_text),
                )
            with k3:
                render_kpi_card(
                    t("kpi_rem"), f"{int(total_rem_pos):,}", "pcs", "amber",
                    t("kpi_rem_sub"),
                )
            with k4:
                render_kpi_card(
                    t("kpi_rate"), total_pct_str, "", "violet", t("kpi_rate_sub"),
                )

            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown(
                f'<div class="section-kicker">{t("kick_remain", m=m_code)}</div>',
                unsafe_allow_html=True,
            )
            kpi_row_marker()
            r1, r2, r3 = st.columns(3, gap="small")
            with r1:
                render_kpi_card(
                    t("kpi_rem_qty", m=m_code), f"{int(order_remain_qty):,}", "pcs", "red",
                    t("kpi_rem_qty_sub", n=len(df_rem_pos)),
                )
            with r2:
                render_kpi_card(
                    t("kpi_rem_kg", m=m_code), f"{order_remain_kg:,.1f}", "kg", "cyan",
                    t("kpi_rem_kg_sub"),
                )
            with r3:
                render_kpi_card(
                    t("kpi_cont"), f"{cont_remain:,.2f}", "cont", "teal", t("kpi_cont_sub"),
                )

        with top_right:
            with st.container(border=True):
                st.markdown(f"#### {t('chart_total')}")
                if total_exp > 0 or total_missing > 0:
                    done_ratio = (
                        round((total_exp / (total_exp + total_missing)) * 100, 1)
                        if (total_exp + total_missing) > 0
                        else 0.0
                    )
                    fig_total_pie = make_fig(
                        [go.Pie(
                            labels=[t("pie_done"), t("pie_missing")],
                            values=[total_exp, total_missing],
                            hole=0.7, sort=False, direction="clockwise", textinfo="none",
                            marker=dict(colors=["#10B981", "#F97316"], line=dict(color="#FFFFFF", width=3)),
                            hovertemplate="<b>%{label}</b><br>%{value:,.0f} pcs<br>%{percent}<extra></extra>",
                        )],
                        height=270,
                        margin=dict(t=6, b=6, l=6, r=6),
                        annotations=[
                            dict(text=f"<b>{done_ratio}%</b>", x=0.5, y=0.55,
                                 font=dict(size=34, color="#0F172A"), showarrow=False),
                            dict(text=t("pie_center"), x=0.5, y=0.40,
                                 font=dict(size=12, color="#64748B"), showarrow=False),
                        ],
                    )
                    st.plotly_chart(fig_total_pie, config=PLOT_CONFIG, **STRETCH_PLOT)
                else:
                    st.info(t("no_chart"))

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        # Bảng chính và bảng QUY TRÌNH ĐẶC BIỆT xếp TRÊN - DƯỚI (toàn chiều rộng), không đặt cạnh nhau
        col_table = st.container()
        col_summary = st.container()

        with col_table:
            with st.container(border=True):
                st.markdown(f"#### {t('tbl_title')}")

                table_filter_mode = st.radio(
                    "mode",
                    options=["remain", "over", "all"],
                    format_func=lambda k: t(f"mode_{k}"),
                    index=2,
                    horizontal=True,
                    label_visibility="collapsed",
                )
                view_mode = st.radio(
                    "view",
                    options=["card", "table"],
                    format_func=lambda k: t(f"view_{k}"),
                    index=0,
                    horizontal=True,
                    label_visibility="collapsed",
                    key="table_view_mode",
                )
                card_mode = view_mode == "card"

                fs1, fs2 = st.columns([2, 1])
                search_q = fs1.text_input(
                    "search", placeholder=t("search_ph"), label_visibility="collapsed", key="item_search",
                )
                sort_key = fs2.selectbox(
                    "sort",
                    options=["file", "remain", "pct", "need"],
                    format_func=lambda k: f"{t('sort_label')}: {t(f'sort_{k}')}",
                    label_visibility="collapsed",
                    key="item_sort",
                )

                st.markdown(
                    '<div class="legend-row">'
                    f'<span><i class="sw" style="background:#CBD5E1"></i>{t("legend_gray")}</span>'
                    f'<span><i class="sw" style="background:#F9A8D4"></i>{t("legend_pink")}</span>'
                    f'<span><i class="sw" style="background:#7DD3FC"></i>{t("legend_blue")}</span>'
                    "</div>",
                    unsafe_allow_html=True,
                )

                display_cols = [
                    "MÃ ERP", "TÊN HÀNG", "MÀU SẮC", "ODER REMAIN THÁNG TRƯỚC",
                    "ODER THÁNG NÀY", "ODER CẦN XUẤT", "THỰC XUẤT", "REMAIN", "Tỷ lệ %",
                ]
                if has_stock:
                    display_cols.insert(display_cols.index("Tỷ lệ %"), "TỒN WH")

                if table_filter_mode == "remain":
                    df_table_source = df_view[df_view["REMAIN"] > 0].copy().reset_index(drop=True)
                elif table_filter_mode == "over":
                    df_table_source = df_view[df_view["REMAIN"] < 0].copy().reset_index(drop=True)
                else:
                    df_table_source = df_view.copy().reset_index(drop=True)

                # Tìm kiếm theo mã ERP / tên hàng / màu sắc (áp dụng cho bảng, thẻ, dòng tổng, quy trình đặc biệt)
                q = (search_q or "").strip().lower()
                if q:
                    hay = (
                        df_table_source["MÃ ERP"].astype(str) + " "
                        + df_table_source["TÊN HÀNG"].astype(str) + " "
                        + df_table_source["MÀU SẮC"].astype(str)
                    ).str.lower()
                    df_table_source = df_table_source[hay.str.contains(q, regex=False)].reset_index(drop=True)

                # Mặc định giữ nguyên THỨ TỰ TRONG FILE GỐC; chỉ đổi khi người dùng chọn
                sort_cols = {"remain": "REMAIN", "pct": "PCT_NUM", "need": "ODER CẦN XUẤT"}
                if sort_key in sort_cols:
                    df_table_source = df_table_source.sort_values(
                        sort_cols[sort_key], ascending=False, na_position="last", kind="stable"
                    ).reset_index(drop=True)

                table_df = df_table_source[display_cols].copy()

                # Dòng TỔNG CỘNG: cột REMAIN chỉ cộng giá trị dương
                # (riêng chế độ "OVER" thì cộng chính các giá trị âm đang hiển thị)
                sum_prev = table_df["ODER REMAIN THÁNG TRƯỚC"].sum()
                sum_order = table_df["ODER THÁNG NÀY"].sum()
                sum_need = table_df["ODER CẦN XUẤT"].sum()
                sum_exp = table_df["THỰC XUẤT"].sum()
                sum_stock = table_df["TỒN WH"].sum() if has_stock else 0
                if table_filter_mode == "over":
                    sum_rem = table_df["REMAIN"].sum()
                else:
                    sum_rem = table_df.loc[table_df["REMAIN"] > 0, "REMAIN"].sum()
                if sum_order != 0:
                    sum_pct_val = round((1.0 - (sum_rem / sum_order)) * 100.0, 1)
                    sum_pct_str = f"{sum_pct_val:.1f}%" if sum_pct_val > 0 else "-"
                else:
                    sum_pct_str = "-"

                total_table_row = pd.DataFrame([{
                    "MÃ ERP": TOTAL_MARK,
                    "TÊN HÀNG": t("total_items", n=len(table_df)),
                    "MÀU SẮC": "",
                    "ODER REMAIN THÁNG TRƯỚC": sum_prev,
                    "ODER THÁNG NÀY": sum_order,
                    "ODER CẦN XUẤT": sum_need,
                    "THỰC XUẤT": sum_exp,
                    "REMAIN": sum_rem,
                    "Tỷ lệ %": sum_pct_str,
                    **({"TỒN WH": sum_stock} if has_stock else {}),
                }])
                table_df_with_total = pd.concat([table_df, total_table_row], ignore_index=True)

                # Số thẻ hiển thị: reset về mặc định khi đổi bộ lọc / tìm kiếm / sắp xếp
                _sig = (table_filter_mode, q, sort_key, m_code, len(df_table_source), selected_sheet)
                if st.session_state.get("cards_sig") != _sig:
                    st.session_state["cards_sig"] = _sig
                    st.session_state["cards_limit"] = CARDS_STEP
                cards_limit = st.session_state.get("cards_limit", CARDS_STEP)
                shown_n = min(len(df_table_source), cards_limit) if card_mode else len(df_table_source)
                st.markdown(
                    f'<div class="count-badge">{t("showing", a=shown_n, b=len(df_table_source))}</div>',
                    unsafe_allow_html=True,
                )

                if card_mode:
                    render_item_cards(df_table_source, cards_limit)
                    if len(df_table_source) > cards_limit:
                        st.button(
                            t("more_btn", n=min(CARDS_STEP, len(df_table_source) - cards_limit)),
                            key="cards_more", on_click=_more_cards, **STRETCH_BTN,
                        )
                else:
                    st.markdown(
                        html_table(
                            table_df_with_total,
                            headers={c: t(COLKEY[c]) for c in display_cols},
                            row_style=pct_row_bg,
                            is_total=lambda r: r["MÃ ERP"] == TOTAL_MARK,
                            max_height=560,
                        ),
                        unsafe_allow_html=True,
                    )

                st.markdown(
                    '<div class="sum-bar">'
                    f'<span>{t("total_label")} {t("total_items", n=len(table_df))}</span>'
                    f'<span>{t("s_prev")}: {int(sum_prev):,}</span>'
                    f'<span>{t("s_order")}: {int(sum_order):,}</span>'
                    f'<span>{t("s_need")}: {int(sum_need):,}</span>'
                    f'<span>{t("s_exp")}: {int(sum_exp):,}</span>'
                    f'<span>{t("s_rem")}: {int(sum_rem):,}</span>'
                    + (f'<span>{t("s_stock")}: {int(sum_stock):,}</span>' if has_stock else "")
                    + f'<span>{t("s_rate")}: {sum_pct_str}</span>'
                    "</div>"
                    f'<div class="note-small">{t("note_remain")}</div>',
                    unsafe_allow_html=True,
                )

        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
        with col_summary:
            with st.container(border=True):
                st.markdown(f"#### {t('special_title')}")

                rem_work_days = count_remaining_working_days(m_year, m_num)
                today_str = today_local().strftime("%d/%m/%Y")
                if rem_work_days > 0:
                    st.markdown(
                        f'<div class="info-chip">{t("days_left", d=today_str, m=m_code, n=rem_work_days)}</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        f'<div class="info-chip off">{t("month_over", m=m_code)}</div>',
                        unsafe_allow_html=True,
                    )

                if not has_special_col:
                    st.warning(t("no_special_col"))

                proc_series = df_table_source["QUY TRÌNH ĐẶC BIỆT"].astype(str).str.upper()

                def sum_col_by_keyword(pattern, col_name, only_positive=False):
                    m_kw = proc_series.str.contains(pattern, case=False, na=False, regex=True)
                    vals = df_table_source.loc[m_kw, col_name]
                    if only_positive:
                        vals = vals[vals > 0]
                    return int(vals.sum())

                def format_avg(rem_val):
                    if rem_work_days <= 0:
                        return "-"
                    return f"{rem_val / rem_work_days:,.1f}"

                special_specs = [
                    ("BEST MC ODER", r"BEST\s*MC"),
                    ("HAND SEWWING ODER", r"HAND\s*SEW"),
                    ("EMBROIDERY ODER", r"THÊU|THEU|EMBROIDERY"),
                    ("LOOP ODER", r"LOOP"),
                    ("ĐÍNH TEM ODER", r"ĐÍNH\s*TEM|DINH\s*TEM"),
                    ("BATH ROBE", r"BATH\s*ROBE"),
                ]

                summary_items = []
                for label, pat in special_specs:
                    ord_val = sum_col_by_keyword(pat, "ODER THÁNG NÀY")
                    rem_val = sum_col_by_keyword(pat, "REMAIN", only_positive=True)
                    summary_items.append((label, ord_val, rem_val, format_avg(rem_val)))

                total_special_order = sum(item[1] for item in summary_items)
                total_special_remain = sum(item[2] for item in summary_items)
                summary_items.append(
                    (TOTAL_MARK, total_special_order, total_special_remain, format_avg(total_special_remain))
                )

                df_special_summary = pd.DataFrame(
                    summary_items,
                    columns=["QUY TRÌNH ĐẶC BIỆT", "ODER THÁNG NÀY (pcs)", "TỔNG REMAIN (pcs)", "TRUNG BÌNH (pcs/ngày)"],
                )
                st.markdown(
                    html_table(
                        df_special_summary,
                        headers={
                            "QUY TRÌNH ĐẶC BIỆT": t("sp_col"),
                            "ODER THÁNG NÀY (pcs)": t("sp_order"),
                            "TỔNG REMAIN (pcs)": t("sp_remain"),
                            "TRUNG BÌNH (pcs/ngày)": t("sp_avg"),
                        },
                        is_total=lambda r: r["QUY TRÌNH ĐẶC BIỆT"] == TOTAL_MARK,
                    ),
                    unsafe_allow_html=True,
                )

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        # ----- Xuất Excel (tiêu đề theo ngôn ngữ đang chọn; được cache) -----
        xlsx_button(
            t("dl_export", m=m_code),
            lambda: build_shipment_xlsx(table_df_with_total, df_special_summary, display_cols, m_code, LANG),
            f"Bao_cao_xuat_hang_Korea_{m_code}.xlsx",
        )

    # =========================================================================
    # TAB 2: BÁO CÁO CHI TIẾT XUẤT HÀNG (lọc theo ngày / invoice / tên hàng)
    # =========================================================================
    with tab_detail:
        render_detail_tab(inv_bytes, inv_md5, data_key, df_info, start_d, end_d, m_code)

    # =========================================================================
    # TAB 3: BÁO CÁO TÌNH HÌNH SỬ DỤNG SỢI
    # =========================================================================
    with tab_yarn:
        with st.container(border=True):
            opt1, opt2, opt3 = st.columns([1.2, 1.3, 1.5])
            with opt1:
                weight_basis = st.radio(
                    t("weight_label"),
                    options=["fabric", "finish"],
                    format_func=lambda k: t("w_fabric") if k == "fabric" else t("w_finish"),
                    index=0,
                )
                weight_col = "Fabric Weight" if weight_basis == "fabric" else "Weight (kg/pcs)"

            with opt2:
                qty_basis = st.radio(
                    t("qty_label"),
                    options=["need", "order"],
                    format_func=lambda k: t("q_need") if k == "need" else t("q_order"),
                    index=0,
                )

            with opt3:
                all_yarns = sorted(df_info["Yarn"].dropna().unique())
                selected_yarns = st.multiselect(
                    t("yarn_filter"), all_yarns, placeholder=t("yarn_ph"),
                )

        yarn_base_mask = pd.Series(True, index=df_info.index)
        if selected_items:
            yarn_base_mask &= df_info["Item Name"].isin(selected_items)
        if selected_yarns:
            yarn_base_mask &= df_info["Yarn"].isin(selected_yarns)

        # --- PHẦN 1: CHI TIẾT THÁNG ĐANG CHỌN ---
        df_y_cur = df_calc[yarn_base_mask].copy()
        if qty_basis == "need":
            df_y_cur["QTY_NEED"] = df_y_cur["ODER CẦN XUẤT"].clip(lower=0)
        else:
            df_y_cur["QTY_NEED"] = df_y_cur["ODER THÁNG NÀY"].clip(lower=0)

        df_y_cur["Sợi cần dùng (kg)"] = df_y_cur["QTY_NEED"] * df_y_cur[weight_col]
        df_y_cur["Sợi đã xuất (kg)"] = df_y_cur["THỰC XUẤT"] * df_y_cur[weight_col]
        df_y_cur["Sợi còn cần (kg)"] = (
            df_y_cur["Sợi cần dùng (kg)"] - df_y_cur["Sợi đã xuất (kg)"]
        ).clip(lower=0)

        yarn_cur_summary = (
            df_y_cur.groupby("Yarn", as_index=False)
            .agg(
                **{
                    "Số mã hàng": ("MÃ ERP", "count"),
                    "SL cần sản xuất (pcs)": ("QTY_NEED", "sum"),
                    "SL thực xuất (pcs)": ("THỰC XUẤT", "sum"),
                    "Sợi cần dùng (kg)": ("Sợi cần dùng (kg)", "sum"),
                    "Sợi đã xuất (kg)": ("Sợi đã xuất (kg)", "sum"),
                    "Sợi còn cần (kg)": ("Sợi còn cần (kg)", "sum"),
                }
            )
            .rename(columns={"Yarn": "LOẠI SỢI"})
            .sort_values(by="Sợi cần dùng (kg)", ascending=False)
            .reset_index(drop=True)
        )

        total_yarn_need = yarn_cur_summary["Sợi cần dùng (kg)"].sum()
        total_yarn_used = yarn_cur_summary["Sợi đã xuất (kg)"].sum()
        total_yarn_rem = yarn_cur_summary["Sợi còn cần (kg)"].sum()
        yarn_pct_done = (
            round((total_yarn_used / total_yarn_need) * 100, 1)
            if total_yarn_need > 0
            else 0.0
        )

        yarn_cur_summary["Tỷ trọng (%)"] = (
            (yarn_cur_summary["Sợi cần dùng (kg)"] / total_yarn_need * 100).round(1)
            if total_yarn_need > 0
            else 0.0
        )

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        kpi_row_marker()
        yk1, yk2, yk3, yk4 = st.columns(4, gap="small")
        with yk1:
            render_kpi_card(
                t("yk_need"), f"{total_yarn_need:,.1f}", "kg", "blue",
                t("yk_need_sub", m=m_code, w=weight_col),
            )
        with yk2:
            render_kpi_card(
                t("yk_used"), f"{total_yarn_used:,.1f}", "kg", "green", t("kpi_exp_sub", p=period_text),
            )
        with yk3:
            render_kpi_card(
                t("yk_rem"), f"{total_yarn_rem:,.1f}", "kg", "amber", t("yk_rem_sub"),
            )
        with yk4:
            render_kpi_card(
                t("yk_rate"), f"{yarn_pct_done}%", "", "violet", t("yk_rate_sub"),
            )

        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

        yc_left, yc_right = st.columns([1.8, 1], gap="medium")

        with yc_left:
            with st.container(border=True):
                st.markdown(f"#### {t('yarn_detail', m=m_code)}")
                st.markdown(
                    html_table(
                        yarn_cur_summary,
                        headers={
                            "LOẠI SỢI": t("yc_type"),
                            "Số mã hàng": t("yc_items"),
                            "SL cần sản xuất (pcs)": t("yc_qty"),
                            "SL thực xuất (pcs)": t("yc_shipped"),
                            "Sợi cần dùng (kg)": t("yc_need_kg"),
                            "Sợi đã xuất (kg)": t("yc_used_kg"),
                            "Sợi còn cần (kg)": t("yc_rem_kg"),
                            "Tỷ trọng (%)": t("yc_share"),
                        },
                        fmt={
                            "Sợi cần dùng (kg)": "{:,.1f}",
                            "Sợi đã xuất (kg)": "{:,.1f}",
                            "Sợi còn cần (kg)": "{:,.1f}",
                            "Tỷ trọng (%)": lambda v: (
                                f'<div class="bar"><span style="width:{min(max(float(v), 0), 100)}%"></span>'
                                f"<b>{float(v):.1f}%</b></div>"
                            ),
                        },
                        raw_cols=("Tỷ trọng (%)",),
                        max_height=440,
                    ),
                    unsafe_allow_html=True,
                )

        with yc_right:
            with st.container(border=True):
                st.markdown(f"#### {t('yarn_share_title', m=m_code)}")
                pie_yarn = yarn_cur_summary[yarn_cur_summary["Sợi cần dùng (kg)"] > 0]
                if not pie_yarn.empty:
                    fig_yarn_pie = make_fig(
                        [go.Pie(
                            labels=pie_yarn["LOẠI SỢI"], values=pie_yarn["Sợi cần dùng (kg)"],
                            hole=0.58, textinfo="percent", textposition="inside",
                            insidetextorientation="horizontal", textfont=dict(size=14, color="#FFFFFF"),
                            marker=dict(
                                colors=[CHART_COLORS[i % len(CHART_COLORS)] for i in range(len(pie_yarn))],
                                line=dict(color="#FFFFFF", width=2.5),
                            ),
                            hovertemplate="<b>%{label}</b><br>%{value:,.1f} kg<br>%{percent}<extra></extra>",
                        )],
                        height=380,
                        annotations=[
                            dict(text=f"<b>{pie_yarn['Sợi cần dùng (kg)'].sum():,.0f}</b>", x=0.5, y=0.57,
                                 font=dict(size=24, color="#0F172A"), showarrow=False),
                            dict(text=t("pie_center_kg"), x=0.5, y=0.45,
                                 font=dict(size=12, color="#64748B"), showarrow=False),
                        ],
                    )
                    st.plotly_chart(fig_yarn_pie, config=PLOT_CONFIG, **STRETCH_PLOT)
                else:
                    st.info(t("no_yarn"))

        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

        # --- PHẦN 2: TỔNG HỢP NHU CẦU SỢI THEO TỪNG THÁNG (NOV -> DEC -> JAN -> FEB) ---
        with st.container(border=True):
            st.markdown(f"#### {t('monthly_title')}")

            df_monthly_yarn = monthly_yarn_table(
                data_key, qty_basis, weight_col, tuple(selected_items), tuple(selected_yarns), df_info, df_daily
            )

            if not df_monthly_yarn.empty:
                pivot_yarn = (
                    df_monthly_yarn.pivot(
                        index="LOẠI SỢI", columns="THÁNG", values="Sợi cần dùng (kg)"
                    )
                    .reindex(columns=MONTH_ORDER, fill_value=0.0)
                    .fillna(0.0)
                )
                pivot_yarn["TỔNG CỘNG (kg)"] = pivot_yarn.sum(axis=1).round(1)
                pivot_yarn = pivot_yarn.sort_values(
                    by="TỔNG CỘNG (kg)", ascending=False
                ).reset_index()
                pivot_yarn.columns.name = None

                total_row = {"LOẠI SỢI": TOTAL_MARK}
                for col_m in MONTH_ORDER + ["TỔNG CỘNG (kg)"]:
                    total_row[col_m] = round(pivot_yarn[col_m].sum(), 1)
                pivot_yarn_display = pd.concat(
                    [pivot_yarn, pd.DataFrame([total_row])], ignore_index=True
                )

                pivot_headers = {"LOẠI SỢI": t("yc_type"), "TỔNG CỘNG (kg)": t("total_kg_col")}
                for m in MONTH_ORDER:
                    pivot_headers[m] = f"{m} (kg)"
                st.markdown(
                    html_table(
                        pivot_yarn_display,
                        headers=pivot_headers,
                        fmt={c: "{:,.1f}" for c in MONTH_ORDER + ["TỔNG CỘNG (kg)"]},
                        is_total=lambda r: r["LOẠI SỢI"] == TOTAL_MARK,
                        max_height=460,
                    ),
                    unsafe_allow_html=True,
                )

                df_chart_m = df_monthly_yarn[df_monthly_yarn["Sợi cần dùng (kg)"] > 0]
                if not df_chart_m.empty:
                    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
                    yarn_order = list(pivot_yarn["LOẠI SỢI"])
                    bar_traces = []
                    for i_m, m_name in enumerate(MONTH_ORDER):
                        sub_m = df_chart_m[df_chart_m["THÁNG"] == m_name]
                        if sub_m.empty:
                            continue
                        bar_traces.append(go.Bar(
                            name=m_name, x=sub_m["LOẠI SỢI"], y=sub_m["Sợi cần dùng (kg)"],
                            marker=dict(color=MONTH_PALETTE[i_m % len(MONTH_PALETTE)], line=dict(width=0)),
                            hovertemplate="<b>%{x}</b><br>%{fullData.name}: %{y:,.1f} kg<extra></extra>",
                        ))
                    fig_yarn_bar = make_fig(
                        bar_traces,
                        height=420, barmode="group", bargap=0.22, bargroupgap=0.06, hovermode="x unified",
                        margin=dict(t=10, b=10, l=8, r=8),
                        legend=dict(title=None, orientation="h", y=1.1, x=0.5, xanchor="center", font=dict(size=14)),
                        xaxis=dict(title=None, tickangle=-30, showgrid=False, linecolor="#CBD5E1",
                                   tickfont=dict(size=13), categoryorder="array", categoryarray=yarn_order),
                        yaxis=dict(title=None, gridcolor="#E3ECF8", zeroline=False,
                                   tickformat=",.0f", ticksuffix=" kg", tickfont=dict(size=12.5)),
                    )
                    st.plotly_chart(fig_yarn_bar, config=PLOT_CONFIG, **STRETCH_PLOT)

                # ----- Xuất Excel báo cáo sợi (được cache) -----
                xlsx_button(
                    t("dl_yarn"),
                    lambda: build_yarn_xlsx(yarn_cur_summary, pivot_yarn_display, pivot_headers, m_code, LANG),
                    f"Bao_cao_su_dung_soi_Korea_{m_code}.xlsx",
                )
    # =========================================================================
    # TAB 4: BÁO CÁO PHỤ LIỆU (LABEL / BOX) THEO SỐ LƯỢNG CÒN LẠI
    # =========================================================================
    with tab_acc:
        _has_acc = bool((df_info["LABEL"] != "").any() or (df_info["BOX"] != "").any())
        if not _has_acc:
            st.info(t("acc_no_cols"))
        else:
            with st.container(border=True):
                ao1, ao2, ao3 = st.columns([1.1, 1.9, 1.2])
                with ao1:
                    acc_kind = st.radio(
                        t("acc_kind"), options=["LABEL", "BOX"], horizontal=True, key="acc_kind",
                        format_func=lambda k: t("acc_label") if k == "LABEL" else t("acc_box"),
                    )
                with ao2:
                    acc_basis = st.radio(
                        t("acc_basis"), options=["goc", "can"], key="acc_basis",
                        format_func=lambda k: t("acc_b_goc") if k == "goc" else t("acc_b_can"),
                    )
                with ao3:
                    acc_only_rem = st.checkbox(t("acc_only_rem"), value=True, key="acc_only_rem")

            _acc_mask = pd.Series(True, index=df_calc.index)
            if selected_items:
                _acc_mask &= df_calc["TÊN HÀNG"].isin(selected_items)
            df_acc_src = df_calc[_acc_mask]
            g_label, g_box, _acc_ex, _acc_missing = accessory_tables(df_acc_src, acc_basis, t("acc_unset"))
            g_cur = g_label if acc_kind == "LABEL" else g_box
            kind_txt = t("acc_label") if acc_kind == "LABEL" else t("acc_box")
            unit_txt = "pcs" if acc_kind == "LABEL" else t("acc_unit_box")

            acc_need = float(g_cur["tinh"].sum())
            acc_rem = float(g_cur["con"].sum())
            acc_done = acc_need - acc_rem
            acc_rate = round(acc_done / acc_need * 100, 1) if acc_need > 0 else 0.0
            basis_txt = t("acc_b_goc") if acc_basis == "goc" else t("acc_b_can")

            st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
            kpi_row_marker()
            ak1, ak2, ak3, ak4, ak5 = st.columns(5, gap="small")
            with ak1:
                render_kpi_card(t("acc_kpi_types"), f"{len(g_cur):,}", "", "teal",
                                t("acc_kpi_types_sub", k=acc_kind, m=m_code))
            with ak2:
                render_kpi_card(t("acc_kpi_need"), f"{int(acc_need):,}", unit_txt, "blue",
                                t("acc_kpi_need_sub", b=basis_txt))
            with ak3:
                render_kpi_card(t("acc_kpi_done"), f"{int(acc_done):,}", unit_txt, "green",
                                t("kpi_exp_sub", p=period_text))
            with ak4:
                render_kpi_card(t("acc_kpi_rem"), f"{int(acc_rem):,}", unit_txt, "amber", t("acc_kpi_rem_sub"))
            with ak5:
                render_kpi_card(t("acc_kpi_rate"), f"{acc_rate}%", "", "violet", t("acc_kpi_rate_sub"))

            st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

            # --- Biểu đồ: top 15 còn lại nhiều nhất ---
            top = g_cur[g_cur["con"] > 0].head(15).iloc[::-1]
            with st.container(border=True):
                st.markdown(f"#### {t('acc_chart_title', k=acc_kind, m=m_code)}")
                if top.empty:
                    st.info(t("acc_empty"))
                else:
                    short = [(n if len(n) <= 46 else n[:44] + "…") for n in top["name"]]
                    done_v = (top["tinh"] - top["con"]).clip(lower=0)
                    fig_acc = make_fig(
                        [
                            go.Bar(y=short, x=done_v, orientation="h", name=t("acc_c_done"),
                                   marker_color="#10B981", customdata=top["name"],
                                   hovertemplate="<b>%{customdata}</b><br>%{x:,.0f} " + unit_txt + "<extra></extra>"),
                            go.Bar(y=short, x=top["con"], orientation="h", name=t("acc_c_rem"),
                                   marker_color="#F59E0B", customdata=top["name"],
                                   text=[f"{v:,.0f}" for v in top["con"]], textposition="outside", cliponaxis=False,
                                   hovertemplate="<b>%{customdata}</b><br>%{x:,.0f} " + unit_txt + "<extra></extra>"),
                        ],
                        height=max(300, 34 * len(top) + 90), barmode="stack",
                        margin=dict(t=10, b=10, l=8, r=40),
                        yaxis=dict(automargin=True, tickfont=dict(size=12.5)),
                        xaxis=dict(gridcolor="#E2E8F0", tickformat=","),
                    )
                    st.plotly_chart(fig_acc, config=PLOT_CONFIG, **STRETCH_PLOT)

            st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

            # --- Bảng tổng hợp ---
            g_tbl = g_cur[g_cur["con"] > 0] if acc_only_rem else g_cur
            with st.container(border=True):
                st.markdown(f"#### {t('acc_table_title', k=acc_kind, m=m_code)}")
                if g_tbl.empty:
                    st.info(t("acc_empty"))
                else:
                    cn = {k_: t(k_) for k_ in ("acc_c_name", "acc_c_items", "acc_c_goc", "acc_c_can",
                                                "acc_c_done", "acc_c_rem", "acc_c_pct")}
                    tbl = pd.DataFrame({
                        cn["acc_c_name"]: g_tbl["name"], cn["acc_c_items"]: g_tbl["items"],
                        cn["acc_c_goc"]: g_tbl["goc"], cn["acc_c_can"]: g_tbl["can"],
                        cn["acc_c_done"]: g_tbl["xuat"], cn["acc_c_rem"]: g_tbl["con"],
                        cn["acc_c_pct"]: g_tbl["pct"],
                    })
                    _tg, _tt = float(g_tbl["tinh"].sum()), float(g_tbl["con"].sum())
                    tot = {
                        cn["acc_c_name"]: TOTAL_MARK, cn["acc_c_items"]: g_tbl["items"].sum(),
                        cn["acc_c_goc"]: g_tbl["goc"].sum(), cn["acc_c_can"]: g_tbl["can"].sum(),
                        cn["acc_c_done"]: g_tbl["xuat"].sum(), cn["acc_c_rem"]: _tt,
                        cn["acc_c_pct"]: (1 - _tt / _tg) * 100 if _tg > 0 else 0.0,
                    }
                    tbl = pd.concat([tbl, pd.DataFrame([tot])], ignore_index=True)
                    st.markdown(
                        html_table(
                            tbl,
                            fmt={cn["acc_c_pct"]: lambda v: (
                                f'<div class="bar"><span style="width:{min(max(float(v), 0), 100)}%"></span>'
                                f"<b>{float(v):.1f}%</b></div>")},
                            raw_cols=(cn["acc_c_pct"],),
                            max_height=520,
                            is_total=lambda r: r.get(cn["acc_c_name"]) == TOTAL_MARK,
                        ),
                        unsafe_allow_html=True,
                    )
                st.caption(t("acc_note"))
                if acc_kind == "BOX":
                    st.caption(t("acc_note_box"))
                    if _acc_missing:
                        st.warning(t("acc_missing_ppb", n=_acc_missing))

            # --- Xem các mã hàng dùng một phụ liệu ---
            if not g_tbl.empty:
                with st.container(border=True):
                    pick_names = g_tbl["name"].tolist()
                    pick = st.selectbox(t("acc_pick"), pick_names, key="acc_pick")
                    _key = g_tbl.loc[g_tbl["name"] == pick, "_k"].iloc[0]
                    ex_k = _acc_ex[acc_kind]
                    sub = ex_k[ex_k["_k"] == _key]
                    sub = sub[(sub["SL_TINH"] > 0) | (sub["THỰC XUẤT"] > 0)]
                    st.markdown(f"**{t('acc_detail_title', n=len(sub))}**")
                    _is_box = acc_kind == "BOX"
                    _cg, _cc, _cd, _cr = (
                        ("TH_GOC", "TH_CAN", "TH_XUAT", "TH_CON") if _is_box
                        else ("SL_GOC", "SL_CAN", "THỰC XUẤT", "CÒN LẠI")
                    )
                    _cols = {t("col_erp"): sub["MÃ ERP"], t("col_item"): sub["TÊN HÀNG"], t("col_color"): sub["MÀU SẮC"]}
                    if _is_box:
                        _cols[t("acc_c_ppb")] = sub["PPB"]
                    _cols.update({
                        cn["acc_c_goc"]: sub[_cg], cn["acc_c_can"]: sub[_cc],
                        cn["acc_c_done"]: sub[_cd], cn["acc_c_rem"]: sub[_cr],
                    })
                    sub_tbl = pd.DataFrame(_cols).sort_values(cn["acc_c_rem"], ascending=False)
                    st.markdown(html_table(sub_tbl, max_height=360), unsafe_allow_html=True)

            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
            _heads = {"name": t("acc_c_name"), "items": t("acc_c_items"), "goc": t("acc_c_goc"),
                      "can": t("acc_c_can"), "done": t("acc_c_done"), "rem": t("acc_c_rem"), "pct": t("acc_c_pct")}
            xlsx_button(
                t("acc_dl"),
                lambda: build_accessory_xlsx(g_label, g_box, df_acc_src, acc_basis, m_code, _heads),
                f"Bao_cao_phu_lieu_{m_code}.xlsx",
            )

else:
    st.markdown(
        f'<div class="dashboard-header">{LOGO_HTML}<div>'
        f'<div class="dashboard-title">{t("header_title")}</div>'
        f'<div class="dashboard-subtitle">{t("welcome_sub")}</div>'
        f"</div></div>",
        unsafe_allow_html=True,
    )
    st.info(t("welcome_info"))
