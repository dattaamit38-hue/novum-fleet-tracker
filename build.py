"""Build the fleet schedule map (fleet_map.html) from the position list workbook.

Usage:  python3 build.py [path/to/positions.xlsx]

What comes from where:
  * Vessel specs, remarks, SIRE dates and charter dates are read straight from the workbook.
  * The port-call schedule is free text in the "Remarks" column, so it is transcribed by hand
    in SCHEDULE below (each entry keeps the remark text it came from). Update SCHEDULE when a
    new position list arrives, then re-run this script.
  * Sea routes are approximate waypoint paths (ROUTES) so lines follow open water instead of
    crossing land. They are for display, not navigation.
"""
import json, math, re, sys, datetime as dt
from pathlib import Path
import openpyxl

HERE = Path(__file__).parent
XLSX = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "data" / "positions.xlsx"
SPEED_KN = 12.0
INTERNAL_FILE = "novum-fleet-tracker-internal.html"   # gitignored: holds commercial cargo data  # assumed speed when a departure/arrival time is missing

# ----------------------------------------------------------------------------- ports
# lat, lon. Dongying is east of the antimeridian; it is stored "unwrapped" (lon - 360)
# so the Pacific crossing draws as one continuous line.
PORTS = {
    "Guayanilla":    ("Guayanilla, PR", 17.98, -66.77),
    "Rotterdam":     ("Rotterdam, NL", 51.95, 4.05),
    "NYH":           ("New York Harbor", 40.66, -74.06),
    "Itacoatiara":   ("Itacoatiara, BR", -3.145, -58.43),
    "Manaus":        ("Manaus, BR", -3.14, -60.02),
    "BarraNorte":    ("Barra Norte (Amazon bar)", 1.55, -49.75),
    "Bayovar":       ("Bayovar, PE", -5.82, -81.06),
    "Dongying":      ("Dongying, CN", 38.07, 118.98 - 360),
    "PortArthur":    ("Port Arthur, TX", 29.87, -93.93),
    "Nederland":     ("Nederland, TX", 29.97, -93.99),
    "StCharles":     ("St. Charles, LA", 29.96, -90.36),
    "Palenque":      ("Palenque, DR", 18.22, -70.17),
    "StCroix":       ("St. Croix, USVI", 17.69, -64.74),
    "Barcelona":     ("Barcelona, ES", 41.34, 2.16),
    "TTSTS":         ("T&T offshore (STS)", 10.55, -61.72),
    "PortOfSpain":   ("Port of Spain anchorage, TT", 10.65, -61.52),
    "Macapa":        ("Macapá, BR", -0.05, -51.10),
    "SanJuan":       ("San Juan, PR", 18.46, -66.11),
    "StEustatius":   ("St. Eustatius", 17.48, -62.98),
    "Cristobal":     ("Cristóbal, PA", 9.35, -79.91),
    "Balboa":        ("Balboa, PA", 8.95, -79.57),
    "Galveston":     ("Galveston, TX", 29.31, -94.79),
    "Antigua":       ("St. John's, Antigua", 17.12, -61.87),
    "Valencia":      ("Valencia, ES", 39.44, -0.31),
    "Georgetown":    ("Georgetown, GY", 6.81, -58.16),
    "VreedEnHoop":   ("Vreed en Hoop, GY", 6.81, -58.19),
}

# ----------------------------------------------------------------------------- route pieces
AMAZON = [  # Manaus -> Barra Norte
    (-3.14, -60.02), (-3.2, -59.3), (-3.145, -58.43), (-2.95, -57.55), (-2.63, -56.74),
    (-2.2, -56.1), (-1.92, -55.52), (-2.35, -54.85), (-2.15, -54.2), (-1.85, -53.3),
    (-1.55, -52.6), (-1.35, -51.9), (-1.1, -51.45), (-0.5, -51.25), (-0.05, -51.1),
    (0.5, -50.45), (1.0, -50.0), (1.55, -49.75)]
AMAZON_ITA = AMAZON[2:]            # Itacoatiara -> Barra Norte
GUIANA = [(1.55, -49.75), (3.5, -49.3), (5.5, -51.0), (7.5, -54.5), (9.0, -57.5), (10.9, -59.6)]
GATE = [(10.9, -59.6), (11.6, -60.3), (11.85, -61.4), (11.9, -62.2)]   # Atlantic -> Caribbean S of Grenada
CARIB_TO_GUAY = [(11.9, -62.2), (14.5, -64.0), (16.8, -65.8), (17.98, -66.77)]
CARIB_TO_YUC = [(11.9, -62.2), (12.6, -66.0), (14.5, -73.0), (17.0, -79.5), (20.0, -84.5),
                (21.8, -85.6), (24.0, -86.5)]
GULF_PA = [(29.87, -93.93), (29.68, -93.85), (28.8, -93.4), (26.5, -90.0), (24.0, -86.5)]
MISS = [(28.88, -89.45), (29.15, -89.25), (29.37, -89.53), (29.55, -89.75), (29.8, -89.95),
        (29.95, -90.06), (29.93, -90.2), (29.96, -90.36)]                # SW Pass -> St. Charles
NED_TO_SWP = [(29.97, -93.99), (29.88, -93.93), (29.68, -93.85), (29.0, -92.5), (28.6, -90.5),
              (28.75, -89.6), (28.88, -89.45)]
SWP_TO_PAL = [(28.88, -89.45), (28.6, -89.3), (24.0, -86.5), (21.8, -85.6), (20.0, -84.5),
              (19.0, -82.0), (18.6, -80.0), (17.3, -77.0), (17.4, -74.5), (17.2, -71.6),
              (17.9, -70.5), (18.22, -70.17)]
GUAY_NYH = [(17.98, -66.77), (17.85, -67.3), (18.25, -67.55), (18.8, -67.7), (20.0, -68.3),
            (25.0, -70.5), (33.0, -73.0), (38.5, -73.5), (40.42, -73.85), (40.55, -74.03),
            (40.66, -74.06)]
PACIFIC = [(-5.82, -81.06), (-5.9, -81.5), (-3.0, -90.0), (5.0, -120.0), (18.0, -160.0),
           (27.0, -190.0), (28.0, -215.0), (29.0, -221.0), (30.4, -227.0), (30.92, -228.7),
           (30.92, -229.7), (31.0, -231.0), (33.0, -235.0), (36.5, -236.7), (37.6, -237.0),
           (38.3, -238.4), (38.3, -239.1), (38.1, -240.4), (38.07, 118.98 - 360)]
STX_BCN = [(17.69, -64.74), (18.3, -63.8), (20.0, -61.0), (28.0, -45.0), (34.0, -25.0),
           (36.0, -10.0), (35.95, -5.6), (36.2, -4.0), (36.6, -1.6), (38.3, 0.6),
           (38.85, 0.85), (40.3, 1.4), (41.34, 2.16)]
STX_STS = [(17.69, -64.74), (16.0, -63.6), (13.5, -62.3), (12.0, -62.05), (11.0, -61.9),
           (10.70, -61.82), (10.62, -61.72), (10.55, -61.72)]
STS_GEO = [(10.55, -61.72), (10.62, -61.72), (10.70, -61.82), (10.85, -61.6), (10.9, -61.0),
           (10.98, -60.75), (10.5, -59.8), (8.5, -58.6), (7.2, -58.2), (6.85, -58.17), (6.81, -58.16)]
GEO_POS = list(reversed(STS_GEO))[:-3] + [(10.70, -61.82), (10.62, -61.72), (10.65, -61.52)]
GEO_POS[0] = (6.81, -58.19)   # Monarca 1 sails from Vreed en Hoop
POS_STS = [(10.65, -61.52), (10.6, -61.62), (10.55, -61.72)]


def rev(p): return list(reversed(p))
def join(*parts):
    out = []
    for p in parts:
        out.extend(p if not out else p[1:] if out[-1] == p[0] else p)
    return out


# Rotterdam -> Guayanilla, following Asopos's Signal AIS track across Biscay and the Atlantic
ROTT_GUAY = [(51.95, 4.05), (51.98, 3.6), (51.6, 2.3), (51.0, 1.45), (50.3, -0.5), (49.9, -3.0), (49.2, -5.5),
             (48.0, -7.9), (45.35, -13.1), (42.58, -17.42), (39.76, -21.93), (37.96, -24.55), (31.0, -35.0),
             (23.0, -52.0), (19.2, -62.0), (18.25, -63.9), (17.98, -64.9), (17.8, -66.0), (17.98, -66.77)]

MACAPA_IN = [(1.55, -49.75), (1.0, -50.0), (0.5, -50.45), (-0.05, -51.1)]     # Barra Norte -> Macapá
_ita_up = rev(AMAZON_ITA)                                                      # Barra Norte -> Itacoatiara
MACAPA_ITA = _ita_up[_ita_up.index((-0.05, -51.1)):]
STX_VLC = STX_BCN[:STX_BCN.index((36.6, -1.6)) + 1] + [(37.5, -0.3), (38.5, 0.4), (39.2, 0.0), (39.44, -0.31)]
VLC_BCN = [(39.44, -0.31), (39.6, 0.3), (40.3, 1.2), (41.0, 1.9), (41.34, 2.16)]

GUAY_SJU = [(17.98, -66.77), (17.85, -66.4), (17.9, -65.6), (17.95, -65.2), (18.4, -65.15), (18.55, -65.6),
            (18.52, -66.05), (18.46, -66.11)]
SJU_STATIA = [(18.46, -66.11), (18.55, -65.6), (18.6, -64.5), (18.2, -64.0), (17.45, -63.3), (17.48, -62.98)]
STATIA_CRISTOBAL = [(17.48, -62.98), (17.2, -63.3), (13.6, -71.5), (9.6, -79.85), (9.35, -79.91)]
CANAL = [(9.35, -79.91), (9.27, -79.92), (9.15, -79.85), (9.12, -79.70), (9.02, -79.61), (8.99, -79.59), (8.95, -79.57)]
PAL_GAL = rev(SWP_TO_PAL)[:rev(SWP_TO_PAL).index((24.0, -86.5)) + 1] + [(26.5, -90.0), (28.8, -93.4), (29.2, -94.6), (29.31, -94.79)]
GAL_BN = [(29.31, -94.79), (29.2, -94.6), (28.8, -93.4)] + GULF_PA[GULF_PA.index((26.5, -90.0)):]
GEO_ANTIGUA = [(6.81, -58.19), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.5, -59.8), (12.5, -59.0), (15.5, -60.3),
               (16.6, -60.9), (16.95, -61.95), (17.12, -61.87)]

ROUTES = {
    ("Guayanilla", "SanJuan"): GUAY_SJU,
    ("SanJuan", "StEustatius"): SJU_STATIA,
    ("StEustatius", "Cristobal"): STATIA_CRISTOBAL,
    ("Cristobal", "Balboa"): CANAL,
    ("Palenque", "Galveston"): PAL_GAL,
    ("Galveston", "BarraNorte"): join(GAL_BN, rev(CARIB_TO_YUC), rev(GATE), rev(GUIANA)),
    ("BarraNorte", "Manaus"): rev(AMAZON),
    ("Itacoatiara", "BarraNorte"): AMAZON_ITA,
    ("BarraNorte", "Guayanilla"): join(GUIANA, GATE, CARIB_TO_GUAY),
    ("StCroix", "Georgetown"): join(STX_STS, STS_GEO),
    ("VreedEnHoop", "Antigua"): GEO_ANTIGUA,
    # Georgetown -> St. Croix on the Atlantic side, through the St. Lucia Channel (ATA Voyager's reported track)
    ("Georgetown", "StCroix"): [(6.81, -58.16), (8.5, -58.6), (10.5, -59.4), (11.5, -59.49), (13.6, -60.6),
                                (14.25, -61.0), (15.5, -62.8), (17.4, -64.5), (17.69, -64.74)],
    ("PortArthur", "Macapa"): join(GULF_PA, rev(CARIB_TO_YUC), rev(GATE), rev(GUIANA), MACAPA_IN),
    ("Macapa", "Itacoatiara"): MACAPA_ITA,
    ("StCroix", "Valencia"): STX_VLC,
    ("Valencia", "Barcelona"): VLC_BCN,
    ("PortOfSpain", "TTSTS"): [(10.65, -61.52), (10.6, -61.62), (10.55, -61.72)],
    ("Rotterdam", "Guayanilla"): ROTT_GUAY,
    ("Guayanilla", "NYH"): GUAY_NYH,
    ("NYH", "Guayanilla"): rev(GUAY_NYH),
    ("BarraNorte", "Itacoatiara"): rev(AMAZON_ITA),
    ("Itacoatiara", "Guayanilla"): join(AMAZON_ITA, GUIANA, GATE, CARIB_TO_GUAY),
    ("Bayovar", "Dongying"): PACIFIC,
    ("PortArthur", "BarraNorte"): join(GULF_PA, rev(CARIB_TO_YUC), rev(GATE), rev(GUIANA)),
    ("BarraNorte", "Itacoatiara"): rev(AMAZON_ITA),
    ("Itacoatiara", "Manaus"): rev(AMAZON[:3]),
    ("Manaus", "Itacoatiara"): AMAZON[:3],
    ("Nederland", "StCharles"): join(NED_TO_SWP, MISS),
    ("StCharles", "Palenque"): join(rev(MISS), SWP_TO_PAL),
    ("StCroix", "Barcelona"): STX_BCN,
    ("StCroix", "TTSTS"): STX_STS,
    ("TTSTS", "Georgetown"): STS_GEO,
    ("VreedEnHoop", "PortOfSpain"): GEO_POS,
    ("PortOfSpain", "TTSTS"): POS_STS,
}

# ----------------------------------------------------------------------------- schedule
# Times are local time as written in the report (report date 25 Nov 2026).
# AM=08:00, PM=16:00, LPM=18:00, EAM=04:00, Noon=12:00 when no hour is given.
# etb = estimated time of berthing where the remarks give one (etb=None: ETB TBC).
# "est": True marks a time not in the report (worked out at SPEED_KN or from the open date).
REPORT_DATE = "2026-12-09"

SCHEDULE = {
    # From the position list of 9 Dec 2026 (TC Position List / Dec 09th 2026, from Outlook).
    # alongside=True: the list says the ship is at berth now, so an older stopped-off-port AIS position
    # does not hold it at the anchorage.
    "ASOPOS": dict(
        status="At sea", origin="Guayanilla",
        stops=[
            dict(port="NYH", arr="2026-12-13T20:00", dep="2026-12-16T16:00", act="Load", voy="26DPP165",
                 tbc=False, note="Jones Act waiver obtained; ETA NYH 13/2000LT (expecting heavy weather); ETS 16 PM"),
            dict(port="Guayanilla", arr="2026-12-22T04:00", dep="2026-12-24T08:00", act="Discharge", voy="26DPP165",
                 tbc=False, note="ETA Guayanilla 22 EAM; ETS 24 AM"),
            dict(port="SanJuan", arr="2026-12-24T16:00", dep="2026-12-25T12:00", act="Discharge", voy="26DPP165",
                 tbc=True, note="ETA San Juan 24 PM; open San Juan 25 Dec (TBC)"),
        ]),
    "VALLE BIANCA": dict(
        status="Discharging", origin=None,
        stops=[
            dict(port="Guayanilla", arr="2026-12-10T11:00", dep="2026-12-12T18:00", act="Discharge", etb="2026-12-11T08:00",
                 voy="26DPP132", tbc=False, note="ETA 10/1100LT; ETB 11 AM; ETS 12/1800LT"),
            dict(port="SanJuan", arr=None, dep="2026-12-14T16:00", act="Discharge", voy="26DPP132",
                 tbc=False, note="ETA San Juan 12 LPM (list); ETS 14 PM"),
            dict(port="StEustatius", arr="2026-12-15T08:00", dep="2026-12-16T16:00", act="Port call", voy="Next voyage",
                 tbc=True, note="ETA St. Eustatius 15 AM (TBC); ETS 16 PM"),
            dict(port="Cristobal", arr="2026-12-20T08:00", dep=None, act="Transit", voy="Next voyage",
                 tbc=False, note="ETA Cristóbal 20 AM; Panama Canal transit (about 2 days waiting allowed)"),
            dict(port="Balboa", arr="2026-12-22T16:00", dep="2026-12-24T12:00", act="Port call", voy="Next voyage",
                 tbc=True, note="ETA Balboa 22 PM (TBC); open Balboa 24 Dec (TBC)"),
        ]),
    "VALVERDE": dict(
        status="At sea", origin=None,
        stops=[
            dict(port="Bayovar", arr=None, dep="2026-11-27T03:00", act="Load", voy="26DPP142",
                 tbc=False, note="Sailed Bayovar 27 Nov 0300LT"),
            dict(port="Dongying", arr="2026-12-27T15:00", dep="2026-12-29T12:00", act="Discharge",
                 voy="26DPP142", tbc=True, note="ETA Dongying 27 Dec 1500LT; open 29 Dec (TBC)"),
        ]),
    "XANTHOS": dict(
        status="Loading", origin=None,
        stops=[
            dict(port="Manaus", arr=None, dep="2026-12-09T06:00", act="Discharge", voy="26DPP129",
                 tbc=False, note="Completed discharge and tank preparation at Manaus"),
            dict(port="Itacoatiara", arr="2026-12-09T16:00", dep="2026-12-17T16:00", act="Load", alongside=True,
                 voy="26DPP150", tbc=False, note="ETA Ita 09 PM; loading from 10 Dec 06:48 (ops update); ETS Ita 17 PM"),
            dict(port="BarraNorte", arr="2026-12-19T08:00", dep="2026-12-19T08:00", act="Transit", voy="26DPP150",
                 tbc=False, note="Earliest departure to catch the tidal window at Barra Norte 19 AM"),
            dict(port="Guayanilla", arr="2026-12-27T04:00", dep="2026-12-29T08:00", act="Discharge", voy="26DPP150",
                 tbc=True, note="ETA Guayanilla (TBC) 27 EAM; ETS 29 AM"),
            dict(port="SanJuan", arr="2026-12-29T16:00", dep="2026-12-31T12:00", act="Discharge", voy="26DPP150",
                 tbc=True, note="San Juan 29 PM; open 31 Dec (TBC)"),
        ]),
    "VICTORY": dict(
        status="At sea", origin="StCharles",   # sailed St. Charles early Dec; time estimated
        stops=[
            dict(port="Palenque", arr="2026-12-11T19:00", dep="2026-12-15T16:00", act="Discharge", etb=None,
                 voy="26DPP157", tbc=False, note="ETA Palenque (RV position) 11/1900LT; ETS 15 PM"),
            dict(port="Galveston", arr="2026-12-20T16:00", dep="2026-12-22T16:00", act="Load", voy="26DPP172",
                 tbc=False, note="ETA Galveston 20 PM; ETS 22 PM"),
            dict(port="BarraNorte", arr="2027-01-03T18:00", dep="2027-01-03T18:00", act="Transit", voy="26DPP172",
                 tbc=False, note="ETA Barra Norte 03 Jan LPM"),
            dict(port="Manaus", arr="2027-01-06T16:00", dep=None, act="Discharge", voy="26DPP172",
                 tbc=False, note="ETA Manaus 06 Jan PM"),
        ]),
    "HIGH CHALLENGE": dict(
        status="At anchorage", origin=None,
        window=dict(label="Redelivery to owners", start="2026-12-23T00:00", end="2026-12-24T23:59"),
        stops=[
            dict(port="Valencia", arr="2026-12-09T16:00", dep="2026-12-11T12:00", act="Discharge", etb="2026-12-10T08:00",
                 voy="26DPP151", tbc=True, note="Arrived Valencia 09/1600LT; ETB 10 AM; ETS 11/1200LT (TBC)"),
            dict(port="Barcelona", arr="2026-12-12T04:00", dep="2026-12-13T08:00", act="Discharge",
                 voy="26DPP151", tbc=True, note="ETA 12/0400LT (TBC); ETS 13 AM (TBC); next voyage: load Barcelona, discharge Skikda (TBC)"),
        ]),
    "ATA VOYAGER": dict(
        status="At sea", origin="Georgetown",   # discharged at Georgetown before this voyage; time estimated
        stops=[
            dict(port="StCroix", arr="2026-12-12T20:00", dep="2026-12-14T20:00", act="Load", voy="26DPP160",
                 tbc=False, note="ETA St. Croix 12/2000LT; ETS 14/2000LT"),
            dict(port="Georgetown", arr="2026-12-18T02:00", dep="2026-12-21T12:00", act="Discharge", voy="26DPP160",
                 tbc=True, note="ETA Georgetown 18/0200LT; open 21 Dec (TBC)"),
        ]),
    "MONARCA 1": dict(
        status="At anchorage", origin=None,
        stops=[
            dict(port="VreedEnHoop", arr="2026-12-10T14:30", dep="2026-12-13T08:00", act="Discharge", etb="2026-12-10T14:30",
                 voy="26DPP143", tbc=False, note="At anchor Georgetown; ETB Vreed en Hoop 10/1430LT; ETS 13 AM"),
            dict(port="Antigua", arr="2026-12-16T08:00", dep=None, act="Port call", voy="Next voyage",
                 tbc=True, note="ETA Antigua (TBC) 16 AM (TBC)"),
        ]),
    "PRIMA N": dict(
        status="Delivering", origin=None, region=("Off Western Sahara", 24.0, -16.8, 250),
        window=dict(label="Delivery to Novum at St. Croix", start="2027-01-01T00:00", end="2027-01-07T23:59"),
        stops=[]),
    "ALMA MARINE": dict(
        status="Held in port", origin=None, region=("Conakry, Guinea", 9.51, -13.71, 40),
        window=dict(label="Open St. Croix (end Dec)", start="2026-12-24T00:00", end="2026-12-31T23:59"),
        stops=[]),
}

# Latest noon reports from the vessels (read from Outlook, 10 Dec 2026). Times are UTC; positions as reported.
# eta: the master's own ETA for the next port, local time as written in the report.
NOON_REPORTS = {
    "ASOPOS": dict(time="2026-12-10T17:00:00Z", lat=25.368, lon=-73.028, sog=13.6, hdg=320, cond="Ballast", where="At sea",
                   eta="New York 13 Dec 14:00 LT", eta_iso="2026-12-13T14:00", eta_port="NYH"),
    "VALLE BIANCA": dict(time="2026-12-10T16:00:00Z", lat=17.881, lon=-66.784, sog=0.0, hdg=193, cond="Laden", where="In port, Guayanilla"),
    "VALVERDE": dict(time="2026-12-10T22:00:00Z", lat=11.498, lon=-146.360, sog=13.3, hdg=291, cond="Laden", where="At sea",
                     eta="Dongying 28 Dec 09:00 LT (report also says ETA Ningbo 27 Dec 12:00 LT)", eta_iso="2026-12-28T09:00", eta_port="Dongying"),
    "VICTORY": dict(time="2026-12-10T16:00:00Z", lat=17.238, lon=-76.238, sog=13.0, hdg=97, cond="Laden", where="At sea",
                    eta="Palenque 11 Dec 19:00 LT", eta_iso="2026-12-11T19:00", eta_port="Palenque"),
    "HIGH CHALLENGE": dict(time="2026-12-10T11:00:00Z", lat=39.404, lon=-0.260, sog=0.0, hdg=None, cond="Laden", where="In port, Valencia",
                           eta="ETD Valencia 11 Dec 20:00 LT", eta_iso="2026-12-11T20:00", eta_port="Valencia", eta_kind="ETD"),
    "ATA VOYAGER": dict(time="2026-12-10T16:00:00Z", lat=11.510, lon=-59.487, sog=9.9, hdg=334, cond="Ballast", where="At sea",
                        eta="St. Croix 12 Dec 12:00 LT", eta_iso="2026-12-12T12:00", eta_port="StCroix"),
    "MONARCA 1": dict(time="2026-12-10T16:00:00Z", lat=6.977, lon=-58.047, sog=0.0, hdg=None, cond="Laden", where="At anchor off Georgetown, ready to discharge",
                      eta="Vreed en Hoop 10 Dec 14:30 LT", eta_iso="2026-12-10T14:30", eta_port="VreedEnHoop"),
    "XANTHOS": dict(time=None, eta="Guayanilla 26 Dec 16:00 LT (master, 9 Dec; tentative)", eta_iso="2026-12-26T16:00", eta_port="Guayanilla"),
}

# Agents' latest ETB / ETS (read from Outlook, 10-11 Dec 2026). Local times. Only what agents (or port updates
# sent to them) actually state; anything not given stays as in the position list.
#   etb / ets: new times; berthed: actual all-fast time; etc: completion if given; source + note for the page.
AGENT_UPDATES = {
    ("VALLE BIANCA", "Guayanilla"): dict(etb="2026-12-11T08:30", source="Agent Ayala Colón (Ponce), 11 Dec",
        note="Berth occupied; drifting 2 nm off pilot station; pilot and tug booked 11 Dec 08:30 LT for Corco berth 4"),
    ("MONARCA 1", "VreedEnHoop"): dict(berthed="2026-12-10T16:36", etc="2026-12-11T04:00", source="Saybolt inspection update, 11 Dec",
        note="All fast 10 Dec 16:36; discharge started 18:00; tentative ETC 11 Dec 04:00; part discharge here, balance for Kingston (Georgetown)"),
    ("HIGH CHALLENGE", "Valencia"): dict(etb="2026-12-11T16:00", source="Port update to agents (Alfaship / Rocamonzo), 11 Dec",
        note="At Valencia south anchorage S7; ETB 11 Dec PM after Ievoli Star"),
    ("VICTORY", "Palenque"): dict(etb="2026-12-13T08:00", source="Agent Pérez y Cía plan, 10 Dec",
        note="Inspectors embark 2 nm off the SBM, internal transfer drifting 5 nm offshore, ready to berth about 13 Dec 08:00 LT"),
}

# Things in the workbook that look inconsistent; shown under "Data notes" in the page.
NOTES = [
    dict(vessel="VALLE BIANCA", text="Valle Bianca: the list gives ETS Guayanilla 12/1800 and ETA San Juan 12 LPM, which can't both hold (about 110 nm apart). The page keeps the Guayanilla ETS and works out the San Juan arrival."),
    dict(vessel="VICTORY", text="Victory: open date is 13 Dec PM but the remarks give ETS Palenque 15 PM. 'Palanque' is read as Palenque, Dominican Republic."),
    dict(vessel="XANTHOS", text="Xanthos: 'ETS San Juan 29 PM' is read as the San Juan arrival; open 31 Dec."),
    dict(vessel="HIGH CHALLENGE", text="High Challenge: next voyage Barcelona to Skikda (TBC) is not drawn; redelivery to owners around 23-24 Dec."),
    dict(vessel="PRIMA N", text="Prima N: no particulars (year, DWT, size) in the position list."),
]

# ----------------------------------------------------------------------------- helpers
def apply_agent_updates(vessel, stops):
    """Take ETB/ETS from the agents; where a later ETB pushes past the listed ETS, keep the listed time alongside
    and move the sailing and the following calls back by the same amount (marked as estimated)."""
    for i, s in enumerate(stops):
        u = next((u for (vn, port), u in AGENT_UPDATES.items() if vessel_key(vn) == vessel_key(vessel) and port == s["port"]), None)
        if not u:
            continue
        old_etb = s.get("etb") or s.get("arr")
        s["agent"] = dict(source=u["source"], note=u["note"])
        if u.get("berthed"):
            s["etb"] = u["berthed"]; s["agent"]["berthed"] = True
        if u.get("etb"):
            s["etb"] = u["etb"]
        if u.get("etc"):
            s["agent"]["etc"] = u["etc"]
        if u.get("ets"):
            s["dep"] = u["ets"]
        new_etb = s.get("etb")
        if new_etb and s.get("dep") and t(new_etb) >= t(s["dep"]) - dt.timedelta(hours=6):
            stay = (t(s["dep"]) - t(old_etb)) if old_etb else dt.timedelta(hours=24)
            stay = max(stay, dt.timedelta(hours=12))
            shift = t(new_etb) + stay - t(s["dep"])
            s["dep"] = iso(t(s["dep"]) + shift); s["est_dep"] = True
            s["agent"]["shifted"] = round(shift.total_seconds() / 3600)
            for n in stops[i + 1:]:          # later calls move back by the same amount
                for k in ("arr", "dep", "etb"):
                    if n.get(k):
                        n[k] = iso(t(n[k]) + shift)
                n["est_arr"] = n["est_dep"] = True
                n["shifted"] = round(shift.total_seconds() / 3600)


def nm(a, b):
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 2 * 3440.065 * math.asin(math.sqrt(h))

def path_nm(p): return sum(nm(p[i], p[i + 1]) for i in range(len(p) - 1))
def t(s): return dt.datetime.fromisoformat(s)
def iso(d): return d.strftime("%Y-%m-%dT%H:%M")

def route(a, b):
    if (a, b) in ROUTES:
        return [list(x) for x in ROUTES[(a, b)]]
    pa, pb = PORTS[a], PORTS[b]
    print(f"  ! no waypoint route for {a} -> {b}; drawing a straight line")
    return [[pa[1], pa[2]], [pb[1], pb[2]]]

def norm(name): return re.sub(r"[^A-Z0-9]", "", str(name or "").upper())

def num(v):
    return v if isinstance(v, (int, float)) else None

# ----------------------------------------------------------------------------- read workbook
def read_workbook():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["Position List"]
    report_date = ws["A1"].value
    vessels, segment = [], None
    for row in ws.iter_rows(min_row=1, values_only=True):
        name = row[0]
        if not isinstance(name, str) or not name.strip():
            continue
        if name.strip() == "Vessel Name" or name.startswith("Novum"):
            continue
        if all(v is None or str(v).strip() == "" for v in row[1:12]):
            segment = name.strip().replace(" Vessels", "")
            continue
        vessels.append(dict(
            name=name.strip(), key=norm(name), segment=segment,
            year=num(row[1]), dwt=num(row[2]), cubics=num(row[3]), draft=num(row[4]),
            beam=num(row[5]), loa=num(row[6]), cargoes=row[7], open_pos=row[8],
            open_date=str(row[9]).strip() if row[9] else None, current=row[10],
            remarks=re.sub(r"\s{2,}", "  ", str(row[11] or "")).strip()))
    sire = {}
    for row in wb["SIRE dates"].iter_rows(min_row=5, values_only=True):
        if isinstance(row[0], str) and row[0] != "Vessel Name" and not row[0].endswith("Vessels"):
            sire[norm(row[0])] = dict(
                last=row[1].date().isoformat() if isinstance(row[1], dt.datetime) else None,
                place=row[2],
                due=row[3].date().isoformat() if isinstance(row[3], dt.datetime) else None,
                remark=(row[6] or "").strip() or None)
    charter = {}
    if "Sheet2" in wb.sheetnames:
        for row in wb["Sheet2"].iter_rows(min_row=2, values_only=True):
            if row[1]:
                charter[norm(row[1])] = dict(delivery=row[2], earliest=row[3], latest=row[4])
    return report_date, vessels, sire, charter


def read_signal_positions():
    """Daily AIS positions exported from Signal (data/signal_positions_*.xlsx; newest file wins).
    Each row is one vessel-day: average lat/lon, speed, heading, loading state, AIS destination and ETA."""
    files = sorted((HERE / "data").glob("signal_positions_*.xlsx"))
    if not files:
        return None, {}
    wb = openpyxl.load_workbook(files[-1], data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    head = [str(h).strip() if h else "" for h in rows[0]]
    col = {h: i for i, h in enumerate(head)}
    need = ["DayDate", "VesselName", "AverageLatitude", "AverageLongitude"]
    if any(n not in col for n in need):
        print(f"  ! {files[-1].name}: expected columns {need}")
        return files[-1].name, {}
    out = {}
    for r in rows[1:]:
        if not r or not r[col["VesselName"]] or r[col["AverageLatitude"]] is None:
            continue
        g = lambda k: r[col[k]] if k in col else None
        day = g("DayDate"); eta = g("EtaToDestination")
        out.setdefault(norm(g("VesselName")), []).append(dict(
            day=day.date().isoformat() if isinstance(day, dt.datetime) else str(day)[:10],
            lat=round(float(g("AverageLatitude")), 4), lon=round(float(g("AverageLongitude")), 4),
            sog=g("Speed"), heading=g("HeadingDirection"), state=g("LoadingState"), move=g("MovementState"),
            dest=g("AisDestinationPortName"), dest_country=g("AisDestinationCountryName"),
            eta=eta.strftime("%Y-%m-%dT%H:%M") if isinstance(eta, dt.datetime) else None,
            draught=g("AverageDraught"), cargo=g("CargoType") or None, days_since_ais=g("DaysSinceLastAis"),
            voyage=g("VoyageNumber")))
    for k in out:
        out[k].sort(key=lambda x: x["day"])
    print(f"Signal positions: {files[-1].name}, {sum(len(v) for v in out.values())} vessel-days for {len(out)} vessels")
    return files[-1].name, out


def read_ops():
    """Cargo lines from the latest operations update email (data/ops_*.json, made by tools/ops_from_msg.py)."""
    files = sorted((HERE / "data").glob("ops_*.json"))
    if not files:
        return None, []
    merged, src = {}, {}
    for f in files:   # oldest first, so a newer update replaces the same vessel + ref
        dd = json.loads(f.read_text()); fd = re.search(r"(\d{4}-\d{2}-\d{2})", f.name)
        for r in dd.get("rows", []):
            key = (vessel_key(r.get("VESSEL / BARGES", "")), (r.get("REF") or "").strip(), (r.get("PRODUCT") or "").strip())
            merged[key] = r; src[key] = fd[1] if fd else None
        if f == files[-1]:
            latest_keys = {(vessel_key(r.get("VESSEL / BARGES", "")), (r.get("REF") or "").strip(), (r.get("PRODUCT") or "").strip()) for r in dd.get("rows", [])}
    d = json.loads(files[-1].read_text())
    # lines only in older updates are kept only for fleet ships' real refs (not TBN/TBC lines)
    d["rows"] = [dict(r, _asof=src[k]) for k, r in merged.items() if k in latest_keys or k[1].startswith("26")]
    clean = lambda v: "" if str(v or "").strip() in ("/", "-") else str(v or "").strip()
    rows = []
    for r in d.get("rows", []):
        g = lambda k: clean(r.get(k))
        rows.append(dict(operator=g("OPERATOR"), vessel=g("VESSEL / BARGES"), ref=g("REF"), product=g("PRODUCT"),
                         buy=g("BUY"), loadport=g("LOADPORT"), qty=g("QTY (BBLS)"), loading_window=g("LOADING WINDOW"),
                         nor_load=g("NOR"), bl=g("B/L"), sale=g("SALE"), disport=g("DISPORT"),
                         delivery_window=g("DELIVERY WINDOW"), nor_disch=g("NOR 2"), cod=g("COD / PUMP DATE"),
                         dem=g("DEM RATE"), credit=g("CREDIT STATUS"), update=g("OPS UPDATE"), asof=r.get("_asof")))
    m = re.search(r"(\d{4}-\d{2}-\d{2})", files[-1].name)
    print(f"Operations update: {d.get('subject')} ({len(rows)} cargo lines)")
    return dict(subject=d.get("subject"), date=m[1] if m else None), rows


def vessel_key(name):   # "MONARCA I" and "Monarca 1" are the same ship
    k = norm(name)
    return re.sub(r"I$", "1", k) if re.search(r"[A-Z]I$", k) and not k.endswith("II") else k


def parse_charter_date(s):
    """'Nov 10 '26/ 1400LT; 1900Z' -> '2026-11-10'"""
    if not isinstance(s, str):
        return None
    m = re.match(r"([A-Za-z]+)\s+(\d{1,2})\s+'(\d{2})", s.strip())
    if not m:
        return None
    try:
        return dt.datetime.strptime(f"{m[1][:3]} {m[2]} 20{m[3]}", "%b %d %Y").date().isoformat()
    except ValueError:
        return None


# ----------------------------------------------------------------------------- build
def build():
    report_date, vessels, sire, charter = read_workbook()
    rd = report_date.date() if isinstance(report_date, dt.datetime) else dt.date.fromisoformat(REPORT_DATE)
    sig_file, sig = read_signal_positions()
    if sig:
        latest = max(r["day"] for rows in sig.values() for r in rows)
        if dt.date.fromisoformat(latest) < rd - dt.timedelta(days=3):
            print(f"  Signal positions ({latest}) are older than the position list ({rd}); not used")
            sig_file, sig = None, {}
    ops_src, ops = read_ops()
    rd = report_date.date() if isinstance(report_date, dt.datetime) else dt.date.fromisoformat(REPORT_DATE)
    print(f"Report date {rd}; {len(vessels)} vessels in workbook")
    out = []
    for v in vessels:
        sched = SCHEDULE.get(v["key"].replace("1", " 1").strip()) or next(
            (s for k, s in SCHEDULE.items() if norm(k) == v["key"]), None)
        if sched is None:
            print(f"  ! {v['name']}: no schedule entry, shown in the list only")
            sched = dict(status=v["current"] or "Unknown", origin=None, stops=[])
        stops = [dict(s) for s in sched["stops"]]
        for s in stops:
            s["name"], s["lat"], s["lon"] = PORTS[s["port"]]
            s["est_dep"] = s["est_arr"] = False
        apply_agent_updates(v["name"], stops)
        legs = []
        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            p = route(a["port"], b["port"])
            d = path_nm(p)
            if a["dep"] is None and b["arr"]:
                a["dep"], a["est_dep"] = iso(t(b["arr"]) - dt.timedelta(hours=d / SPEED_KN)), True
            if b["arr"] is None and a["dep"]:
                b["arr"], b["est_arr"] = iso(t(a["dep"]) + dt.timedelta(hours=d / SPEED_KN)), True
            legs.append(dict(path=p, nm=round(d)))
        origin = None
        if sched.get("origin") and stops:
            p = route(sched["origin"], stops[0]["port"])
            d = path_nm(p)
            origin = dict(port=sched["origin"], name=PORTS[sched["origin"]][0],
                          dep=sched.get("origin_dep") or iso(t(stops[0]["arr"]) - dt.timedelta(hours=d / SPEED_KN)),
                          est=not sched.get("origin_dep"), path=p, nm=round(d))
        s = sire.get(v["key"], {})
        c = charter.get(v["key"], {})
        out.append(dict(
            **{k: v[k] for k in ("name", "segment", "year", "dwt", "cubics", "draft", "beam", "loa",
                                 "cargoes", "open_pos", "open_date", "current", "remarks")},
            status=sched["status"], stops=stops, legs=legs, origin=origin,
            region=dict(zip(("label", "lat", "lon", "km"), sched["region"])) if sched.get("region") else None,
            window=sched.get("window"),
            signal=sig.get(v["key"], []),
            cargo=[o for o in ops if vessel_key(o["vessel"]) == vessel_key(v["name"])],
            noon=next((n for k, n in NOON_REPORTS.items() if vessel_key(k) == vessel_key(v["name"])), None),
            charter=dict(delivery=c.get("delivery"), earliest=parse_charter_date(c.get("earliest")),
                         latest=parse_charter_date(c.get("latest")),
                         earliest_raw=c.get("earliest"), latest_raw=c.get("latest")) if c else None))
    # Voyage history: every noon-report position used, kept in track_history.json (positions only, committed).
    hist_path = HERE / "track_history.json"
    try:
        hist = json.loads(hist_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        hist = {}
    for k, n in NOON_REPORTS.items():
        if n.get("lat") is None or n.get("lon") is None or not n.get("time"):
            continue
        lst = hist.setdefault(k.upper(), [])
        if not any(p["t"] == n["time"] for p in lst):
            lst.append(dict(t=n["time"], lat=round(n["lat"], 3), lon=round(n["lon"], 3), sog=n.get("sog"), src="Noon"))
        lst.sort(key=lambda p: p["t"])
    hist_path.write_text(json.dumps(hist, indent=0), encoding="utf-8")
    for v in out:
        v["hist"] = hist.get(v["name"].upper(), [])
    # Sea-lane network for drawing past tracks: every waypoint route, so the dotted history line between two
    # reported positions follows open water instead of cutting across land.
    sea_net, seen = [], set()
    extra = [  # lanes no route uses yet: Caribbean side of the Lesser Antilles, Antigua to the Virgin Islands
        [(12.0, -62.05), (13.0, -61.6), (13.8, -61.3), (14.6, -61.35), (15.4, -61.6), (16.1, -62.0), (16.9, -62.1), (17.3, -62.6),
         (17.6, -63.5), (17.69, -64.74)],
        [(17.0, -61.9), (16.9, -62.1)]]
    for pth in list(ROUTES.values()) + extra:
        key = tuple((round(la, 3), round(lo, 3)) for la, lo in pth)
        if key not in seen and tuple(reversed(key)) not in seen:
            seen.add(key); sea_net.append([list(x) for x in key])
    data = dict(report_date=rd.isoformat(), speed_kn=SPEED_KN, source=XLSX.name, notes=NOTES, signal_file=sig_file, ops_source=ops_src, ops=ops,
                generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), vessels=out, sea_net=sea_net)
    tpl = (HERE / "template.html").read_text()
    def write(name, d):
        html = tpl.replace("/*__DATA__*/null", json.dumps(d, separators=(",", ":"), default=str))
        (HERE / name).write_text(html)
        print(f"Wrote {name} ({len(html) // 1024} KB)")
    # Internal version: everything, including cargo lines (counterparties, credit status). Never committed.
    write(INTERNAL_FILE, data)
    # Public version (index.html / fleet_map.html, published by GitHub Pages): no cargo data.
    public = dict(data, ops=[], ops_source=None, vessels=[dict(v, cargo=[]) for v in data["vessels"]])
    write("fleet_map.html", public)
    write("index.html", public)


if __name__ == "__main__":
    build()
