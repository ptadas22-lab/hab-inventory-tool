"""
Settings for the EXPIRY ADD-ON only.
(The main tool's settings are in config.py and are not changed by the add-on.)
"""

# Alert levels by days left to expiry, checked from top to bottom.
# A batch gets the first level whose limit it is within.
ALERT_LEVELS = [
    (30, "CRITICAL"),   # 0-30 days: stop normal dispatch, decide now
    (60, "HIGH"),       # 31-60 days: push sales urgently
    (90, "WATCH"),      # 61-90 days: keep an eye, dispatch first
]
# Note: the last level (WATCH) always ends at the near-expiry window chosen in the
# window / config.py, so if you set the window to 120 days, WATCH = 61-120 days.
# Anything already expired is "EXPIRED"; anything beyond the last limit is "OK".

# Remaining shelf life (% of total shelf life still left).
# Trade/export buyers often refuse stock with low remaining shelf life,
# even if it is not near expiry yet. Below this % the batch is flagged.
MIN_SHELF_LIFE_PCT = 30

# Who the expiry email goes to.
EXPIRY_EMAIL_TO = "QA / Warehouse / Sales Team"
EXPIRY_EMAIL_FROM = "Inventory Planning"
