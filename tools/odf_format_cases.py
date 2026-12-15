"""Source display masks and values for the Calc conversion differential."""

from itertools import product
from pathlib import Path

INTEGER_VALUES = (123456, 12, 0, -253, 1234567891)
DECIMAL_VALUES = (12.25, 0.125, -2.5, 0, 12345.625)
DATE_VALUES = (45678.75, 0.25, 1.5, 0, 45123.987654)

IDENTIFIERS = (
    '00-00-00',
    '0000"."0000',
    '00"~"000',
    '000" kg "000',
    '0"-"00"/"00',
    '000"-"00.00',
    '00"-"00.00"-"00',
    '0000-00.0',
    '00":"00.00',
    '00" / "00.00',
    '0.00"-"00',
    '0.00" "00" "00',
    '00"··"00',
    '00"€"0000',
    '00"%"000',
    '00"_"000',
    '00""00',
    '000\\/000',
    '00\\.00\\.00',
    '00\\&00',
    '00/000',
    '00:00:00',
    '00 + 00',
    '0000 (00)',
    '(00) 0000',
    '"ID-"00-00-00',
    '00"-"0000" / A"',
    '00 000 000',
    '00" "000.000',
    '00"^"00',
    '00"#"00',
)

OPTIONAL_DIGITS = (
    '#00-00-0000',
    '##0"-"000',
    '###"-"0000',
    '00"-"0##',
    '(###) ###-####',
    '\\(###\\)\\ ###\\-####',
    '###-###-####',
    '000-###',
    '000"-"##0',
    '#0 000 000',
    '#0000" "0000',
    '##0.0" "0',
    '##0.00"-"00',
    '#,#00"-"00',
    '000,000"-"00',
    '00"-"00,000',
    '00"-"00,',
    '0.0#"_"00',
    '000"-"00.##',
    '00"/"00.0#',
    '???-000',
    '00"-"0?0',
)

LITERALS = (
    '0" kg " "m"',
    '0.00" " "EUR"',
    '"v" "1."00',
    '"A" "B" 0',
    '"#"0.00"!"',
    '0.000"µs"',
    '"£ "0.000" each"',
    '0.0" % off"',
    '0.0" kWh/day"',
    '0.0" m²"',
    '0.0"wide"  "end"',
    '0.0"\\m"',
    '0.00" & " "VAT"',
    '0.00" : "0.00',
    '0" for "0.00',
    '"revenue: "0" k"',
    '0.00"!" "?"',
    '0.00"kg"\\;',
    '0.0"  " "R"',
)

CURRENCY = (
    '$#,##0.00;[Red]($#,##0.00)',
    '"€"#,##0.00" EUR"',
    '[$€-407]#,##0.00',
    '[$£-809]0.000',
    '[$USD-409]0.00',
    '0.00" CHF"',
    '"USD "0.00" net"',
    '"JPY"000000',
    '0.00"US$"',
    '[$¥-411]000-000',
    '$000-000',
    '"£"00-000',
    '0.00E+00[$$-409]',
    '$0.00E+00',
    '€0.00E+00',
    '[$$-409]0.0E+00',
    '[$$-409]0.0%',
    '0.00%" USD"',
    '$0.00%',
    '€0.0%',
    '[$-0409]0.00 "USD"',
    '0.00 [$CHF-807]',
)

FRACTIONS = (
    '# 0/0',
    '0 ??/??',
    '0 ???/???',
    '# ???/???',
    '# ?/8',
    '# ??/16',
    '0 0/00',
    '0 #/##',
    '0 ?/8',
    '0 ?/4',
    '0 #/8',
    '0 0/8',
    '0 00/00',
    '0 ?/? "in"',
    '# ?/? "cup"',
    '?/?',
    '??/??',
    '0/0',
    '0/00',
    '0 0/0;[Red](0 0/0)',
    '0 0/0" ft"',
    '0 ?/?;[Red]0 ?/?',
    '0 ?/?',
    '0 0/0',
    '0 #/#',
)

PERCENTAGES = (
    '0.0% "discount"',
    '0.0"%" "net"',
    '0.000%%',
    '0.0E+00%',
    '0.00E-00%',
    '0.000E+00"%"',
    '0"%"0',
    '0%0',
    '00%00',
    '0% "of "00',
    '0% 0.0',
    '0.0%0',
    '0% "x" 0%',
    '00" "00%',
    '0%" of "0;[Red](0%" of "0)',
    '0.00%;-0.00%;"zero"',
    '0.00%" " "per month"',
    '[Blue]0.00% "up";[Red]0.00% "down"',
    '0.00%"‰"',
    '0.0% "x "0.0',
)

DATES = (
    'h AM/PM',
    'hh:mm:ss AM/PM',
    'hh:mm:ss.00 AM/PM',
    'h:mm:ss.000 AM/PM',
    'AM/PM h:mm',
    'AM/PM "on" ddd',
    'AM/PM "local"',
    'AM/PM" "hh',
    'hh:mm A/P',
    '"time "h:mm AM/PM',
    'yyyy-mm-dd "at" hh:mm AM/PM',
    'mmm d, yyyy " "hh:mm AM/PM',
    'mm/dd/yyyy h:mm:ss AM/PM',
    '[$-409]d-mmm-yyyy',
    '[$-407]dddd, dd. mmmm yyyy',
    '[$-40C]ddd dd mmmm yyyy',
    '[$-411]yyyy/mm/dd',
    '[$-F800]dddd, mmmm dd, yyyy',
    '[$-F400]h:mm:ss AM/PM',
    '[h]:mm:ss.00',
    'mm:ss.000',
    '[mm]:ss.00',
    '[ss].00',
    'yyyy-mm-dd "T" hh:mm:ss.000',
)

SECTIONS = (
    '[>=100]0.00" big";[<0]0.00" loss";0.00',
    '[>=100]000-000;00-00',
    '[Red][<0]0.0;[Blue]0.0',
    '[Blue]000-000;[Red](000-000);"-"',
    '[Green]00"-"00.00;[Red](00"-"00.00)',
    '[Red]0.00E+00%',
    '[Magenta]0.0%;[Yellow]0.0%',
    '[Color10]00"-"000',
    '[Black]0.000" kg"',
    '[Red]0.00" USD";[Blue](0.00" USD");"none";@',
    '[Blue]00" "00"/"00',
    '[Red]0.0" kg " "net"',
    '[>10]00" "00;[<=10]0000',
    '0.00;[Red](0.00);"-";"text " @',
    '0.00;[Red]-0.00;""',
    '0000-0000;[Red]0000-0000;0',
    '[Blue]0% "of "00;[Red]0.00%',
)

ADDITIONAL = (
    '0.0"+"00',
    '00"-"00.00%',
    '####"_x0041_"##00-00',
    '00"_x005F_x0041_"00',
    '00"_x0022_"00',
    '##00"-"00.0',
    '0000" / "000.00"-"00',
    '00.00"·"000',
    '0% "split" 0%',
    '[s].0',
    '[ss].000',
    '0.00E+00" kg"',
    '"$"0.00E+00',
    '[$$-409]0.00%',
    '0.00" USD"',
    '00"-"00.00;[Red](00"-"00.00)',
    '000"-"00.00#',
)


def masks():
    """Use the same test values across the three Excel input formats."""
    table = Path(__file__).resolve().parents[1] / "crates/litchi-convert/tests/goldens/strict_export_hashes.tsv"
    for line in table.read_text().splitlines()[1:]:
        kind, value, code, *_ = line.split("\t")
        if kind in ("format", "identifier", "simple", "default_height"):
            yield ("" if kind == "default_height" else code), (value,)
    for code in IDENTIFIERS + OPTIONAL_DIGITS:
        yield code, INTEGER_VALUES
    for code in LITERALS + CURRENCY + FRACTIONS + PERCENTAGES + SECTIONS + ADDITIONAL:
        yield code, DECIMAL_VALUES
    for code in DATES:
        yield code, DATE_VALUES


def sweep():
    """Vary separator spelling, position, scale and optional precision."""
    literals = (
        "/", ":", " , ", ".", "-", "+", "@", "‒", "%", "% off", "kg", "X",
        "e+", "x", "*", "/m", "?$", " ", "'", "€", "USD", "£", '""', "  ",
        "", "▲", ";", "\\", "-x-", "&", "—", "°", "[h]", "(", ")", "E+00",
    )
    separators = [f'"{text}"' for text in literals]
    separators.extend("\\" + char for char in "\"'\\%+-][5_!*@&/?#$€.,=:")
    patterns = (
        "00~00", "00-0~000", "0.0~00", "00~00.0#", "0.##~###", "000~##0",
        "##~##0", "0.0~00%", "00~00%", "00~00.0~0", '0~0" "~0', "0.0~0~##",
        "##0.0~#0", "##0.00~##", "00~0~00", '00~00" kg"', "~00-000",
        "00-000~", "0.00E+00~", "~0.00E+00", "0.00%~", "~0.00%", '0.0~" "%"x"',
    )
    codes = [mask.replace("~", sep) for sep, mask in product(separators, patterns)]
    prefixes = ("$", "€", '"USD"', '"%"', "[$$-409]", '"€ " "per"', '"€"', '"£"', '"JPY"', '""', "")
    fields = (
        "0", "0.00", "0.###", "##0-000", "0.00E+00", '0.0"-"0', '00"-"00',
        '00"-"00.0#', "00000", "00.##", "##0.0000",
    )
    suffixes = (
        "%", '"%"', '%"%"', '%"USD"', '%" fee"', '"€"', '"USD"', ' "pct"',
        ' "0"', '%" " "x"',
    )
    codes.extend("".join(parts) for parts in product(prefixes, fields, suffixes))
    codes.extend(("0 ?/?", "[ss].00", "[s].0", "[ss].000", "AM/PM"))
    for places in range(1, 16):
        for minimum in range(1, places + 1):
            fixed = "0" * minimum
            optional = "#" * (places - minimum)
            codes.extend((
                f'0.{fixed}"-"{optional}',
                f'0.{fixed}"-"{"0" * (places - minimum)}',
                f"00-00.{fixed}{optional}",
                f'00-00.{fixed}"."{optional}%',
            ))
    values = (0, 1, -5.5, 0.375, 12.25, 0.03, 99.99999, 45678.789012345, 123456.125)
    unique = dict.fromkeys(codes)
    assert len(unique) == 3025
    for code in unique:
        yield code, values
