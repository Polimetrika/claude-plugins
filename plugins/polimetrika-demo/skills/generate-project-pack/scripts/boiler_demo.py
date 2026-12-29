"""Вымышленные тепловые и газовые ряды для проверки методик котельной."""

from __future__ import annotations

import csv
import json
import math
import random
from collections import defaultdict
from dataclasses import dataclass
from datetime import UTC, date, datetime, time, timedelta
from pathlib import Path
from typing import TYPE_CHECKING
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

if TYPE_CHECKING:
    from collections.abc import Iterable, Mapping, Sequence

    from openpyxl.worksheet.worksheet import Worksheet

HOUR = timedelta(hours=1)
DAY = timedelta(days=1)
GAS_HOUR = 11
HEATING_THRESHOLD = 10.0


def _number(data: Mapping[str, object], key: str, low: float, high: float) -> float:
    raw = data.get(key)
    if type(raw) not in (int, float) or not low <= raw <= high:
        raise ValueError(f"boiler.{key}: требуется число от {low} до {high}")
    return float(raw)


@dataclass(frozen=True)
class BoilerProfile:
    zone: ZoneInfo
    calorific_kcal_m3: float
    efficiency: float
    network_loss: float
    summer_gcal_h: float
    heating_gcal_h_per_degree: float
    consumers: tuple[str, str]
    partial: bool

    @classmethod
    def parse(cls, raw: object, timezone: str) -> BoilerProfile:
        if not isinstance(raw, dict):
            raise ValueError("boiler: ожидается объект со свойствами котельной")
        try:
            zone = ZoneInfo(timezone)
        except ZoneInfoNotFoundError as error:
            raise ValueError("object.timezone: укажите часовой пояс IANA") from error
        consumers = raw.get("consumers")
        if (not isinstance(consumers, list) or len(consumers) != 2
                or any(not isinstance(name, str) or not name.strip() for name in consumers)
                or consumers[0].strip().casefold() == consumers[1].strip().casefold()):
            raise ValueError("boiler.consumers: укажите два различных названия потребителей")
        if type(partial := raw.get("partial", True)) is not bool:
            raise ValueError("boiler.partial: ожидается true или false")
        return cls(
            zone, _number(raw, "calorific_kcal_m3", 4000, 15000),
            _number(raw, "efficiency", 0.5, 1.0), _number(raw, "network_loss", 0, 0.5),
            _number(raw, "summer_gcal_h", 0.01, 50), _number(raw, "heating_gcal_h_per_degree", 0.001, 10),
            (consumers[0].strip(), consumers[1].strip()), partial,
        )


@dataclass(frozen=True)
class BoilerHour:
    at: datetime
    heating: bool
    outdoor: float
    gas_temperature: float
    heat_out: float
    homes: tuple[float, float]
    gas: float
    abnormal: bool
    missing_home: bool

    @property
    def sold(self) -> float:
        return math.fsum(self.homes)

    @property
    def gas_standard(self) -> float:
        return 0.0 if self.abnormal else self.gas


def _hourly_outdoor(
    temperatures: Mapping[datetime, float], zone: ZoneInfo, first: date, last: date,
) -> Iterable[tuple[datetime, float]]:
    start = datetime.combine(first, time(), zone).astimezone(UTC)
    end = datetime.combine(last + DAY, time(), zone).astimezone(UTC)
    while start < end:
        local = start.astimezone(zone)
        yield local, temperatures[local.replace(tzinfo=None)]
        start += HOUR


def _contract_day(at: datetime) -> date:
    return at.date() if at.hour >= GAS_HOUR else at.date() - DAY


def simulate_boiler(
    profile: BoilerProfile, seed: int, temperatures: Mapping[datetime, float], first: date, last: date,
) -> list[BoilerHour]:
    """Отпуск, продажи и газ сходятся по каждому часу. НС и пропуск относятся только к измерениям."""
    weather = list(_hourly_outdoor(temperatures, profile.zone, first, last))
    per_day: dict[date, list[float]] = defaultdict(list)
    for at, temperature in weather:
        per_day[at.date()].append(temperature)
    heating_days = {day for day, values in per_day.items() if math.fsum(values) / len(values) < HEATING_THRESHOLD}
    rng = random.Random(seed + 37)
    rows = []
    for at, outdoor in weather:
        heating = at.date() in heating_days
        demand = profile.heating_gcal_h_per_degree * max(0.0, 18 - outdoor) if heating else 0.0
        # Горячая вода остаётся летом, и у неё два характерных пика в течение суток.
        hot_water = profile.summer_gcal_h * (1.25 if at.hour in (6, 7, 8, 18, 19, 20) else 0.9)
        load = (hot_water + demand) * rng.uniform(0.97, 1.03)
        share = rng.uniform(0.57, 0.63)
        homes = (load * share, load * (1 - share))
        heat_out = math.fsum(homes) / (1 - profile.network_loss)
        gas = round(heat_out * 1_000_000 / (profile.calorific_kcal_m3 * profile.efficiency), 3)
        rows.append(BoilerHour(
            at, heating, outdoor, 7 + 0.25 * outdoor, heat_out, homes, gas,
            profile.partial and _contract_day(at) == last - 2 * DAY,
            profile.partial and at.date() == last - 4 * DAY,
        ))
    return rows


def gas_calendar(hours: Sequence[BoilerHour]) -> dict[datetime, float]:
    """Коммерческий объём (с НС) для счёта по календарным месяцам местного времени."""
    result: dict[datetime, float] = defaultdict(float)
    for hour in hours:
        result[hour.at.replace(tzinfo=None)] += hour.gas
    return result


def group_days(hours: Sequence[BoilerHour], *, contract: bool = False) -> dict[date, list[BoilerHour]]:
    result: dict[date, list[BoilerHour]] = defaultdict(list)
    for hour in hours:
        day = _contract_day(hour.at) if contract else hour.at.date()
        result[day].append(hour)
    return result


def _gas_totals(hours: Sequence[BoilerHour]) -> tuple[float, float, float]:
    standard = math.fsum(hour.gas_standard for hour in hours)
    abnormal = math.fsum(hour.gas for hour in hours if hour.abnormal)
    return standard + abnormal, standard, abnormal


def _complete_gas_days(hours: Sequence[BoilerHour], zone: ZoneInfo) -> dict[date, list[BoilerHour]]:
    days = group_days(hours, contract=True)
    return {
        day: rows for day, rows in days.items()
        if len(rows) * HOUR == (
            datetime.combine(day + DAY, time(GAS_HOUR), zone).astimezone(UTC)
            - datetime.combine(day, time(GAS_HOUR), zone).astimezone(UTC)
        )
    }


def write_gas_archive(path: Path, profile: BoilerProfile, hours: Sequence[BoilerHour], font: str) -> None:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    days = list(_complete_gas_days(hours, profile.zone).items())[-7:]
    pdf = canvas.Canvas(str(path), pagesize=A4, invariant=True)
    pdf.setFont(font, 12)
    pdf.drawString(36, 802, "Синтетический суточный архив корректора природного газа")
    pdf.drawString(36, 778, f"Контрактный час {GAS_HOUR}")
    pdf.drawString(36, 750, "Дата и время Витог Vсу Vнс2 Твкл CRC")
    for index, (day, rows) in enumerate(days):
        total, standard, abnormal = _gas_totals(rows)
        end = day + DAY
        flag = "*" if abnormal else ""
        pdf.drawString(36, 722 - index * 23,
                       f"{day:%d.%m} -{end:%d.%m.%y} {GAS_HOUR:02d}:00{flag} "
                       f"{total:.3f} {standard:.3f} {abnormal:.3f} {len(rows)} AAAA{index + 1:04d}")
    pdf.save()


def _write_heat(sheet: Worksheet, period: str, hours: Sequence[BoilerHour]) -> None:
    sold = None if any(hour.missing_home for hour in hours) else math.fsum(hour.sold for hour in hours)
    sheet.append([period, math.fsum(hour.heat_out for hour in hours), sold])


def write_heat(path: Path, hours: Sequence[BoilerHour]) -> None:
    from openpyxl import Workbook

    workbook = Workbook()
    daily = workbook.active
    daily.title = "По суткам"
    monthly = workbook.create_sheet("По месяцам")
    for sheet, period_title in ((daily, "Дата"), (monthly, "Месяц")):
        sheet.append([period_title, "Тепло на выходе, Гкал", "Проданное тепло, Гкал"])
        for letter in "ABC":
            sheet.column_dimensions[letter].width = 25
    months: dict[str, list[BoilerHour]] = defaultdict(list)
    for day, rows in group_days(hours).items():
        _write_heat(daily, day.isoformat(), rows)
        months[day.strftime("%Y-%m")].extend(rows)
    for month, rows in months.items():
        _write_heat(monthly, month, rows)
    workbook.save(path)


def _window(start: datetime, end: datetime) -> dict:
    return {"start": start.isoformat(), "end": end.isoformat()}


def _channel(point: str, key: str, kind: str) -> dict:
    return {"point": point, "key": key, "kind": kind}


def _observations(hour: BoilerHour, channels: Sequence[dict], window: dict) -> list[dict]:
    values = (None if hour.abnormal else hour.gas, hour.gas, hour.heat_out, hour.homes[0],
              None if hour.missing_home else hour.homes[1], hour.outdoor)
    reasons = {"gas_standard": "gas_abnormal", "house_2": "missing_reading"}
    return [
        {"channel": channel, "instrument": window, "value": value,
         "sources": [f"synthetic:{channel['key']}:{window['start']}"],
         **({"reason": reasons[channel["key"]]} if value is None else {})}
        for channel, value in zip(channels, values, strict=True)
    ]


def write_normalized(path: Path, profile: BoilerProfile, hours: Sequence[BoilerHour]) -> None:
    gas = _channel("gas_inlet", "gas_standard", "gas_standard_m3")
    out = _channel("boiler_outlet", "station_heat", "heat_gcal")
    first = _channel("consumer_1", "house_1", "heat_gcal")
    second = _channel("consumer_2", "house_2", "heat_gcal")
    channels = (gas, _channel("gas_inlet", "gas_total", "gas_total_m3"), out, first, second,
                _channel("weather", "outside", "outdoor_temp_c"))
    end = hours[-1].at.astimezone(UTC) + HOUR
    with path.open("w", encoding="utf-8") as stream:
        json.dump({
            "year": {
                "window": _window(hours[0].at, end),
                "meter": gas,
                "readings": [value for hour in hours for value in _observations(
                    hour, channels, _window(hour.at, hour.at.astimezone(UTC) + HOUR),
                )],
                "weather": [
                    {"day": day.isoformat(), "celsius": math.fsum(row.outdoor for row in rows) / len(rows),
                     "source": f"synthetic:weather:{day}"}
                    for day, rows in group_days(hours).items()
                ],
            },
            "instrument_zone": profile.zone.key,
            "object_zone": profile.zone.key,
            "required_channels": [gas, out, first, second],
            "heat_output": out,
            "heat_consumers": [first["point"], second["point"]],
            "heating_consumers": [first, second],
            "heat_value": {"kcal_m3": profile.calorific_kcal_m3, "source": "synthetic:gas_invoice", "assumed": False},
        }, stream, ensure_ascii=False, separators=(",", ":"))


def write_hourly(path: Path, hours: Sequence[BoilerHour]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        rows = csv.writer(stream, delimiter=";")
        rows.writerow(["Время", "Режим", "Vсу, м³", "Vнс, м³", "Отпуск, Гкал", "Тепло дома 1, Гкал",
                       "Тепло дома 2, Гкал", "Температура улицы, °C", "Температура газа, °C"])
        for hour in hours:
            rows.writerow([
                hour.at.isoformat(), "отопление" if hour.heating else "лето",
                "" if hour.abnormal else hour.gas_standard, hour.gas if hour.abnormal else 0.0,
                hour.heat_out, hour.homes[0], "" if hour.missing_home else hour.homes[1],
                round(hour.outdoor, 3), round(hour.gas_temperature, 3),
            ])


def boiler_summary(profile: BoilerProfile, hours: Sequence[BoilerHour]) -> dict:
    gas, standard, abnormal = _gas_totals(hours)
    out = math.fsum(row.heat_out for row in hours)
    sold = math.fsum(row.sold for row in hours)
    return {
        "calorific_kcal_m3": profile.calorific_kcal_m3,
        "consumers": list(profile.consumers),
        "contract_hour": GAS_HOUR,
        "heat_out_gcal": out,
        "sold_heat_gcal": sold,
        "network_loss_gcal": out - sold,
        "sold_heat_with_missing_gcal": math.fsum(
            row.homes[0] + (0 if row.missing_home else row.homes[1]) for row in hours
        ),
        "gas_total_m3": gas,
        "gas_standard_m3": standard,
        "gas_abnormal_m3": abnormal,
        "gas_measured_share": standard / gas,
        "missing_by_consumer": {profile.consumers[1]: sorted({
            row.at.date().isoformat() for row in hours if row.missing_home
        })},
        "days": [
            {"day": day.isoformat(), "gas_standard_m3": standard_day, "gas_abnormal_m3": abnormal_day,
             "regime": "heating" if rows[0].heating else "summer",
             "heat_out_gcal": math.fsum(row.heat_out for row in rows),
             "sold_heat_gcal": math.fsum(row.sold for row in rows)}
            for day, rows in group_days(hours).items()
            for _, standard_day, abnormal_day in [_gas_totals(rows)]
        ],
        "archive_days": [
            {"day": day.isoformat(), "gas_standard_m3": standard_day, "gas_abnormal_m3": abnormal_day}
            for day, rows in list(_complete_gas_days(hours, profile.zone).items())[-7:]
            for _, standard_day, abnormal_day in [_gas_totals(rows)]
        ],
    }
