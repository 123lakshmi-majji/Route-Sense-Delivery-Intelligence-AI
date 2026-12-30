"""
RouteSense - Task 1
Creates 150 clearly simulated delivery records for Kakinada and
Rajamahendravaram (1-7 November 2026).

Install dependencies once:
    python -m pip install pandas openpyxl numpy

Run:
    python create_routesense_task1.py
"""

import random
import math
from pathlib import Path
from datetime import datetime, timedelta

import numpy as np
import pandas as pd


# Fixed seed makes the same dataset reproducible every time.
random.seed(42)
np.random.seed(42)

PROJECT_ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = PROJECT_ROOT / "Datasets"
OUTPUT_FILE = OUTPUT_DIR / "RouteSense_Task1_Deliveries.xlsx"

COLUMNS = [
    "delivery_id",
    "service_area",
    "pickup_locality",
    "delivery_method",
    "pickup_datetime",
    "distance_km_estimated_at_pickup",
    "traffic_at_pickup",
    "weather_at_pickup",
    "assumed_average_speed_kmph",
    "traffic_factor_used",
    "weather_factor_used",
    "fixed_handling_buffer_minutes",
    "first_estimated_duration_minutes",
    "first_estimated_arrival_datetime",
    "delivery_status",
    "actual_delivery_datetime",
    "actual_duration_minutes",
    "difference_from_first_estimate_minutes",
    "cancellation_reason",
    "additional_details",
]

LOCALITIES = {
    "Kakinada": [
        "Bhanugudi", "Suryaraopeta", "Jagannaickpur", "Ramaraopeta",
        "Ashok Nagar", "Sarpavaram", "Vakalapudi", "Indrapalem",
        "Madhavapatnam", "Turangi"
    ],
    "Rajamahendravaram": [
        "Danavaipeta", "AV Apparao Road", "Morampudi", "Lalacheruvu",
        "Tilak Road", "Prakash Nagar", "Bommuru", "Dowleswaram",
        "Innespeta", "Alcot Gardens"
    ],
}

METHOD_SETTINGS = {
    "Scooter": {"speed": 20, "buffer": 6},
    "Bicycle": {"speed": 12, "buffer": 5},
}

TRAFFIC_FACTORS = {"Low": 1.00, "Medium": 1.20, "High": 1.45}
WEATHER_FACTORS = {"Clear": 1.00, "Cloudy": 1.03, "Light rain": 1.15}

CANCELLATION_REASONS = [
    "Customer cancelled the order",
    "Incorrect delivery address",
    "Order unavailable at pickup",
    "Delivery request withdrawn",
]


def create_pickup_datetime():
    """Choose a pickup time between 8:00 AM and 9:00 PM, Nov 1-7."""
    day_offset = random.randint(0, 6)
    minute_of_day = random.randint(8 * 60, 21 * 60)
    return datetime(2026, 11, 1) + timedelta(
        days=day_offset, minutes=minute_of_day
    )


def create_dataset():
    # Exact status counts: 98 completed, 30 unfinished, 22 cancelled.
    statuses = (
        ["Completed"] * 98
        + ["Unfinished"] * 30
        + ["Cancelled"] * 22
    )
    random.shuffle(statuses)

    # Exactly 75 records per area.
    areas = ["Kakinada"] * 75 + ["Rajamahendravaram"] * 75
    random.shuffle(areas)

    records = []

    for number in range(150):
        delivery_id = f"DEL-{number + 1:03d}"
        area = areas[number]
        method = random.choice(["Scooter", "Bicycle"])
        settings = METHOD_SETTINGS[method]

        pickup_time = create_pickup_datetime()
        distance = round(random.uniform(1.5, 12.0), 2)

        traffic = random.choices(
            ["Low", "Medium", "High"], weights=[30, 50, 20], k=1
        )[0]
        weather = random.choices(
            ["Clear", "Cloudy", "Light rain"], weights=[55, 30, 15], k=1
        )[0]

        speed = settings["speed"]
        buffer = settings["buffer"]
        traffic_factor = TRAFFIC_FACTORS[traffic]
        weather_factor = WEATHER_FACTORS[weather]

        # First ETA uses only information available at pickup.
        travel_time = (distance / speed) * 60
        estimated_duration = math.ceil(
            travel_time * traffic_factor * weather_factor + buffer
        )
        estimated_arrival = pickup_time + timedelta(
            minutes=estimated_duration
        )

        status = statuses[number]
        actual_arrival = None
        actual_duration = None
        difference = None
        cancellation_reason = None

        if status == "Completed":
            # Simulated actual duration; this is NOT used in the first ETA.
            variation = random.uniform(0.82, 1.38)
            actual_duration = max(
                1,
                round(travel_time * variation + random.uniform(2, 8))
            )
            actual_arrival = pickup_time + timedelta(
                minutes=actual_duration
            )
            difference = actual_duration - estimated_duration

        elif status == "Cancelled":
            cancellation_reason = random.choice(CANCELLATION_REASONS)

        if status == "Completed":
            details = "Simulated completed trip; actual time recorded."
        elif status == "Unfinished":
            details = "Simulated trip still in progress; no arrival recorded."
        else:
            details = "Simulated cancelled trip; no arrival recorded."

        records.append({
            "delivery_id": delivery_id,
            "service_area": area,
            "pickup_locality": random.choice(LOCALITIES[area]),
            "delivery_method": method,
            "pickup_datetime": pickup_time,
            "distance_km_estimated_at_pickup": distance,
            "traffic_at_pickup": traffic,
            "weather_at_pickup": weather,
            "assumed_average_speed_kmph": speed,
            "traffic_factor_used": traffic_factor,
            "weather_factor_used": weather_factor,
            "fixed_handling_buffer_minutes": buffer,
            "first_estimated_duration_minutes": estimated_duration,
            "first_estimated_arrival_datetime": estimated_arrival,
            "delivery_status": status,
            "actual_delivery_datetime": actual_arrival,
            "actual_duration_minutes": actual_duration,
            "difference_from_first_estimate_minutes": difference,
            "cancellation_reason": cancellation_reason,
            "additional_details": details,
        })

    df = pd.DataFrame(records, columns=COLUMNS)
    return df


def verify_dataset(df):
    """Check the key Task 1 requirements before saving."""
    assert len(df) == 150, "Dataset must contain exactly 150 rows."
    assert list(df.columns) == COLUMNS, "Column names/order do not match."
    assert df["delivery_id"].nunique() == 150, "Delivery IDs are not unique."

    expected_statuses = {
        "Completed": 98,
        "Unfinished": 30,
        "Cancelled": 22,
    }
    assert df["delivery_status"].value_counts().to_dict() == expected_statuses

    assert df["service_area"].value_counts().to_dict() == {
        "Kakinada": 75,
        "Rajamahendravaram": 75,
    }

    # First ETA duration and arrival must match the pickup-only formula.
    travel = (
        df["distance_km_estimated_at_pickup"]
        / df["assumed_average_speed_kmph"]
    ) * 60
    expected_duration = np.ceil(
        travel * df["traffic_factor_used"]
        * df["weather_factor_used"]
        + df["fixed_handling_buffer_minutes"]
    ).astype(int)

    assert (
        expected_duration == df["first_estimated_duration_minutes"]
    ).all(), "At least one first ETA duration is incorrect."

    expected_arrival = (
        df["pickup_datetime"]
        + pd.to_timedelta(df["first_estimated_duration_minutes"], unit="m")
    )
    assert (
        expected_arrival == df["first_estimated_arrival_datetime"]
    ).all(), "At least one first ETA arrival time is incorrect."

    completed = df["delivery_status"] == "Completed"
    not_completed = ~completed

    assert df.loc[completed, "actual_delivery_datetime"].notna().all()
    assert df.loc[completed, "actual_duration_minutes"].notna().all()
    assert df.loc[not_completed, "actual_delivery_datetime"].isna().all()
    assert df.loc[not_completed, "actual_duration_minutes"].isna().all()
    assert df.loc[not_completed, "difference_from_first_estimate_minutes"].isna().all()

    expected_actual_duration = (
        df.loc[completed, "actual_delivery_datetime"]
        - df.loc[completed, "pickup_datetime"]
    ).dt.total_seconds() / 60
    assert (
        expected_actual_duration
        == df.loc[completed, "actual_duration_minutes"]
    ).all()

    expected_difference = (
        df.loc[completed, "actual_duration_minutes"]
        - df.loc[completed, "first_estimated_duration_minutes"]
    )
    assert (
        expected_difference
        == df.loc[completed, "difference_from_first_estimate_minutes"]
    ).all()

    cancelled = df["delivery_status"] == "Cancelled"
    assert df.loc[cancelled, "cancellation_reason"].notna().all()
    assert df.loc[~cancelled, "cancellation_reason"].isna().all()

    # Only additional_details is intentionally populated for every record.
    required_non_missing = [
        column for column in COLUMNS
        if column not in [
            "actual_delivery_datetime",
            "actual_duration_minutes",
            "difference_from_first_estimate_minutes",
            "cancellation_reason",
        ]
    ]
    assert df[required_non_missing].notna().all().all()

    assert set(df["delivery_method"]) == {"Scooter", "Bicycle"}
    assert set(df["traffic_at_pickup"]) <= set(TRAFFIC_FACTORS)
    assert set(df["weather_at_pickup"]) <= set(WEATHER_FACTORS)

    return True


def main():
    df = create_dataset()
    verify_dataset(df)

    # Ensure the authoritative Datasets folder exists.
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # One plain worksheet, no Excel table or decorative formatting.
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Deliveries", index=False)

    print("RouteSense Task 1 dataset created successfully.")
    print(f"File: {OUTPUT_FILE}")
    print(f"Rows: {len(df)}")
    print(f"Columns: {len(df.columns)}")
    print("\nDelivery status counts:")
    print(df["delivery_status"].value_counts())
    print("\nArea counts:")
    print(df["service_area"].value_counts())
    print("\nUnique delivery IDs:", df["delivery_id"].nunique())
    print("All verification checks passed.")


if __name__ == "__main__":
    main()