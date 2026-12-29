"""Konfigurationsmanagement fuer den Statapult-Simulator.

Laedt physikalische Konstanten und Rauschparameter aus YAML-Dateien
mit Fallback auf eingebaute Defaults.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, Optional

import yaml

from .noise import NoiseModel
from .physics import CatapultPhysics, D_BASE

_DEFAULTS_PATH = Path(__file__).parent / "defaults.yaml"


@dataclass
class CatapultConfig:
    """Gesamtkonfiguration des Simulators."""

    physics: CatapultPhysics = field(default_factory=CatapultPhysics)
    noise: NoiseModel = field(default_factory=NoiseModel)

    @classmethod
    def default(cls) -> CatapultConfig:
        """Erzeugt die Standardkonfiguration aus defaults.yaml."""
        return cls.from_yaml(_DEFAULTS_PATH)

    @classmethod
    def from_yaml(cls, path: str | Path) -> CatapultConfig:
        """Laedt Konfiguration aus einer YAML-Datei."""
        path = Path(path)
        if not path.exists():
            raise FileNotFoundError(f"Konfigurationsdatei nicht gefunden: {path}")

        with open(path, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f)

        return cls._from_dict(data)

    @classmethod
    def _from_dict(cls, data: Dict[str, Any]) -> CatapultConfig:
        cat = data.get("catapult", {})
        phys_data = data.get("physics", {})
        noise_data = data.get("noise", {})

        # Kalibrierung aus YAML laden; Fallback ist die eingebaute
        # Kalibrierung aus physics.py (nicht hart kodieren!)
        calib_data = data.get("calibration", {})

        physics = CatapultPhysics(
            arm_length_m=cat.get("arm_length_cm", 30.0) / 100.0,
            arm_mass_kg=cat.get("arm_mass_g", 50.0) / 1000.0,
            k_base=cat.get("k_base", 80.0),
            efficiency=cat.get("efficiency", 0.78),
            rest_angle_deg=cat.get("rest_angle_deg", 110.0),
            gravity=phys_data.get("gravity", 9.81),
            d_base=calib_data.get("d_base", D_BASE),
        )

        noise = NoiseModel(
            sigma_measurement=noise_data.get("sigma_measurement", 1.5),
            sigma_setup=noise_data.get("sigma_setup", 2.0),
            sigma_rubber=noise_data.get("sigma_rubber", 0.5),
            sigma_release=noise_data.get("sigma_release", 1.0),
            sigma_wind_turbulence=noise_data.get("sigma_wind_turbulence", 0.3),
            operator_sigma=noise_data.get("operator_sigma", 1.0),
            drift_rate=noise_data.get("drift_rate", 0.0),
        )

        return cls(
            physics=physics,
            noise=noise,
        )
