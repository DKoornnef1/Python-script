import pandas as pd
import os
import shutil
import datetime
import re
import requests


# ==========================================
# INSTELLINGEN
# ==========================================

excel_bestand = r"C:\Data_Loggers\Ruwe data kasten en verblijfplaats 2025-2026.xlsx"

csv_map = r"C:\Data_Loggers\Nieuwe_csv"

verwerkt_map = r"C:\Data_Loggers\Verwerkt"


# Kolommen waarmee we dubbele metingen herkennen
duplicate_kolommen = ["Date", "Source.Name"]


# Koppeling van kastcode naar Excel-tabblad
TABBLAD_MAPPING = {

    "V1": "V1_Verblijf",

    "B1": "B1_Liessel",

    "B2": "B2_Gemert",

    "B3": "B3_Handel",

    "B4": "B4_Deurne",

}


# Kolommen zoals ze in de grote database moeten staan
MASTER_COLUMNS = [

    "Date",

    "Temperature_Celsius(℃)",

    "Relative_Humidity(%)",

    "DPT(℃)",

    "VPD(kPa)",

    "Abs Humidity(g/m³)"

]


# ==========================================
# CONTROLEREN OF BESTANDEN EN MAPPEN BESTAAN
# ==========================================

if not os.path.exists(excel_bestand):

    raise FileNotFoundError(
        f"Excelbestand niet gevonden:\n{excel_bestand}"
    )


if not os.path.exists(csv_map):

    raise FileNotFoundError(
        f"CSV-map niet gevonden:\n{csv_map}"
    )


# Map Verwerkt aanmaken als deze nog niet bestaat
os.makedirs(verwerkt_map, exist_ok=True)


# ==========================================
# BACKUP MAKEN
# ==========================================

tijdstip = datetime.datetime.now().strftime(
    "%Y%m%d_%H%M%S"
)


backup_bestand = (
    excel_bestand.replace(
        ".xlsx",
        f"_backup_{tijdstip}.xlsx"
    )
)


shutil.copy2(
    excel_bestand,
    backup_bestand
)


print("💾 Backup gemaakt:")
print(backup_bestand)


# ==========================================
# BESTAANDE EXCEL INLEZEN
# ==========================================

print("\n📖 Bestaande Excel wordt ingelezen...")


excel_data = pd.read_excel(
    excel_bestand,
    sheet_name=None
)


print("✔ Excel succesvol ingelezen")


# ==========================================
# CSV-BESTANDEN OPHALEN
# ==========================================

csv_bestanden = [

    bestand

    for bestand in os.listdir(csv_map)

    if bestand.lower().endswith(".csv")

]


print(
    f"\n📂 CSV-bestanden gevonden: "
    f"{len(csv_bestanden)}"
)


# ==========================================
# CONTROLE AANTAL CSV'S
# ==========================================

if len(csv_bestanden) != 73:

    print(
        "\n⚠ LET OP:"
    )

    print(
        f"Er zijn {len(csv_bestanden)} CSV-bestanden gevonden."
    )

    print(
        "Je verwacht 73 bestanden."
    )

    print(
        "Het script gaat NIET automatisch stoppen."
    )

    print(
        "Controleer dit voordat je doorgaat."
    )


# ==========================================
# TELLERS
# ==========================================

verwerkte_bestanden = 0

foutieve_bestanden = 0

totaal_nieuwe_regels = 0


# ==========================================
# CSV'S VERWERKEN
# ==========================================

for bestand in sorted(csv_bestanden):


    print("\n" + "=" * 60)

    print(
        f"📂 Verwerken: {bestand}"
    )


    pad = os.path.join(
        csv_map,
        bestand
    )


    # --------------------------------------
    # LOGGERCODE UIT BESTANDSNAAM HALEN
    # --------------------------------------

    match = re.match(
        r"([A-Z][0-9]+)",
        bestand
    )


    if not match:

        print(
            "⚠ Ongeldige bestandsnaam - overgeslagen"
        )

        foutieve_bestanden += 1

        continue


    prefix = match.group(1)


    print(
        f"   Kastcode: {prefix}"
    )


    # --------------------------------------
    # CONTROLEREN OF KASTCODE BEKEND IS
    # --------------------------------------

    if prefix not in TABBLAD_MAPPING:

        print(
            f"⚠ Geen mapping gevonden voor {prefix}"
        )

        foutieve_bestanden += 1

        continue


    tabblad = TABBLAD_MAPPING[prefix]


    print(
        f"   Excel-tabblad: {tabblad}"
    )


    # --------------------------------------
    # CSV INLEZEN
    # --------------------------------------

    try:

        nieuwe_data = pd.read_csv(

            pad,

            encoding="utf-8-sig",

            decimal=","

        )


    except Exception as e:

        print(
            f"❌ CSV kon niet worden ingelezen:"
        )

        print(e)

        foutieve_bestanden += 1

        continue


    # --------------------------------------
    # AANTAL KOLOMMEN CONTROLEREN
    # --------------------------------------

    if len(nieuwe_data.columns) != 6:

        print(
            f"❌ Verkeerd aantal kolommen:"
        )

        print(
            f"   Gevonden: {len(nieuwe_data.columns)}"
        )

        print(
            list(nieuwe_data.columns)
        )

        foutieve_bestanden += 1

        continue


    # --------------------------------------
    # KOLOMMEN HERNOEMEN
    # --------------------------------------

    nieuwe_data.columns = MASTER_COLUMNS


    # --------------------------------------
    # SOURCE.NAME TOEVOEGEN
    # --------------------------------------

    nieuwe_data["Source.Name"] = bestand


    # --------------------------------------
    # DATUM OMZETTEN
    # --------------------------------------

    try:

        nieuwe_data["Date"] = pd.to_datetime(

            nieuwe_data["Date"],

            format="%d/%m/%Y %H:%M"

        )


    except Exception as e:

        print(
            "❌ Datum parsing mislukt:"
        )

        print(e)

        print(
            "Eerste datum:"
        )

        print(
            repr(
                nieuwe_data["Date"].iloc[0]
            )
        )

        foutieve_bestanden += 1

        continue


    # --------------------------------------
    # NUMERIEKE KOLOMMEN CONTROLEREN
    # --------------------------------------

    numerieke_kolommen = [

        "Temperature_Celsius(℃)",

        "Relative_Humidity(%)",

        "DPT(℃)",

        "VPD(kPa)",

        "Abs Humidity(g/m³)"

    ]


    for kolom in numerieke_kolommen:

        nieuwe_data[kolom] = pd.to_numeric(

            nieuwe_data[kolom],

            errors="coerce"

        )


    # --------------------------------------
    # BESTAANDE DATA OPHALEN
    # --------------------------------------

    bestaand = excel_data.get(

        tabblad,

        pd.DataFrame()

    )


    # --------------------------------------
    # KOLOMMEN GELIJK MAKEN
    # --------------------------------------

    for kolom in nieuwe_data.columns:

        if kolom not in bestaand.columns:

            bestaand[kolom] = pd.NA


    for kolom in bestaand.columns:

        if kolom not in nieuwe_data.columns:

            nieuwe_data[kolom] = pd.NA


    # Zelfde kolomvolgorde gebruiken

    nieuwe_data = nieuwe_data[
        bestaand.columns
    ]


    # --------------------------------------
    # DATA SAMENVOEGEN
    # --------------------------------------

    aantal_regels_voor = len(
        bestaand
    )


    gecombineerd = pd.concat(

        [

            bestaand,

            nieuwe_data

        ],

        ignore_index=True

    )


    # --------------------------------------
    # DUBBELE REGELS VERWIJDEREN
    # --------------------------------------

    gecombineerd = gecombineerd.drop_duplicates(

        subset=duplicate_kolommen,

        keep="first"

    )


    # --------------------------------------
    # SORTEREN OP DATUM
    # --------------------------------------

    gecombineerd = gecombineerd.sort_values(

        by="Date"

    ).reset_index(

        drop=True

    )


    # --------------------------------------
    # DATA OPSLAAN
    # --------------------------------------

    excel_data[tabblad] = gecombineerd


    # --------------------------------------
    # CSV VERPLAATSEN
    # --------------------------------------

    doel = os.path.join(

        verwerkt_map,

        bestand

    )


    # Als er toevallig al een bestand met
    # dezelfde naam in Verwerkt staat,
    # wordt het niet overschreven.

    if os.path.exists(doel):

        print(
            "⚠ Bestand bestaat al in Verwerkt."
        )

        print(
            "   CSV wordt niet verplaatst."
        )

    else:

        shutil.move(

            pad,

            doel

        )


    # --------------------------------------
    # TELLERS BIJWERKEN
    # --------------------------------------

    verwerkte_bestanden += 1

    totaal_nieuwe_regels += len(
        nieuwe_data
    )


    print(
        f"✔ {len(nieuwe_data)} regels verwerkt"
    )


# ==========================================
# KNMI FUNCTIE
# ==========================================

def haal_knmi_op(station, naam):


    print(
        f"\n🌦 KNMI ophalen: {naam}"
    )


    url = (
        "https://www.daggegevens.knmi.nl/"
        "klimatologie/uurgegevens"
    )


    payload = {

        "start": "2025070101",

        "end":
            datetime.datetime.today()
            .strftime("%Y%m%d")
            + "24",

        "stns": str(station),

        "vars": "T:U",

        "fmt": "json",

    }


    r = requests.post(

        url,

        data=payload,

        timeout=120

    )


    r.raise_for_status()


    df = pd.DataFrame(
        r.json()
    )


    df = df.rename(

        columns={

            "station_code": "STN",

            "date": "date_utc_midnight",

            "hour": "HH"

        }

    )


    date0 = pd.to_datetime(

        df["date_utc_midnight"],

        utc=True

    )


    hh = pd.to_numeric(

        df["HH"]

    )


    df["Date"] = (

        date0

        + pd.to_timedelta(

            hh - 1,

            unit="h"

        )

    ).dt.tz_convert(

        "Europe/Amsterdam"

    )


    df["Date"] = (

        df["Date"]

        .dt.tz_localize(None)

    )


    df["Temperature_Celsius(℃)"] = (

        pd.to_numeric(
            df["T"]
        )

        / 10

    )


    df["Relative_Humidity(%)"] = (

        pd.to_numeric(
            df["U"]
        )

    )


    resultaat = df[

        [

            "Date",

            "Temperature_Celsius(℃)",

            "Relative_Humidity(%)"

        ]

    ].sort_values(

        "Date"

    )


    return resultaat


# ==========================================
# KNMI TOEVOEGEN
# ==========================================

try:


    excel_data["KNMI_Eindhoven"] = (

        haal_knmi_op(

            370,

            "Eindhoven"

        )

    )


    excel_data["KNMI_DeBilt"] = (

        haal_knmi_op(

            260,

            "De Bilt"

        )

    )


except Exception as e:


    print(
        "\n⚠ KNMI kon niet worden opgehaald:"
    )

    print(e)

    print(
        "Bestaande KNMI-tabbladen blijven behouden."
    )


# ==========================================
# EXCEL OPSLAAN
# ==========================================

print(
    "\n💾 Excelbestand wordt opgeslagen..."
)


with pd.ExcelWriter(

    excel_bestand,

    engine="openpyxl",

    mode="w"

) as writer:


    for naam, df in excel_data.items():


        df.to_excel(

            writer,

            sheet_name=naam,

            index=False

        )


# ==========================================
# SAMENVATTING
# ==========================================

print(
    "\n" + "=" * 60
)


print(
    "🎉 KLAAR!"
)


print(
    f"CSV-bestanden verwerkt: "
    f"{verwerkte_bestanden}"
)


print(
    f"CSV-bestanden met fouten: "
    f"{foutieve_bestanden}"
)


print(
    f"Totaal ingelezen regels: "
    f"{totaal_nieuwe_regels}"
)


print(
    "\nExcelbestand:"
)


print(
    excel_bestand
)


print(
    "\nBackup:"
)


print(
    backup_bestand
)


print(
    "\n" + "=" * 60
)


input(
    "\nDruk op Enter om af te sluiten..."
)

# ==========================================
# COMMando's om het script uit te voeren
# LET OP: Voer ze uit in de terminal.
# ==========================================

# Gebruik map Data_Loggers:
# cd C:\Data_Loggers

# Activeer de bestaande Python-omgeving:
# .\Nieuwe_csv\.venv\Scripts\Activate.ps1

# Controleer of het script bestaat:
# dir verwerk_loggers.py

# Voer het script uit:
# python verwerk_loggers.py