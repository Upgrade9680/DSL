import re

def clean_date_str(d_raw):
    if not d_raw:
        return ""
    # Strip all non-digit, non-slash, non-dash characters at start/end
    d_clean = str(d_raw).strip()
    d_clean = re.sub(r'^[^\d]+', '', d_clean)  # Remove leading non-digits (like "- ", "--", "_")
    d_clean = re.sub(r'[^\d]+$', '', d_clean)  # Remove trailing non-digits

    # Replace underscores or multiple slashes/dashes with single dash
    d_clean = re.sub(r'[\_\/\-]+', '-', d_clean)

    # Match DD-MM-YYYY or D-M-YYYY
    parts = d_clean.split('-')
    if len(parts) == 3:
        day, month, year = parts[0], parts[1], parts[2]
        # Clean leading zeroes if 3 digits (e.g., 027 -> 27)
        if len(day) > 2:
            day = day.lstrip('0')
        if len(month) > 2:
            month = month.lstrip('0')
        if len(year) == 2:
            year = "20" + year

        try:
            d_int = int(day)
            m_int = int(month)
            y_int = int(year)
            if 1 <= d_int <= 31 and 1 <= m_int <= 12 and 2000 <= y_int <= 2100:
                return f"{d_int:02d}-{m_int:02d}-{y_int}"
        except ValueError:
            pass

    return d_raw.strip()

def clean_text_str(t_raw):
    if not t_raw:
        return ""
    t_clean = str(t_raw).strip()
    # Remove leading/trailing non-alphanumeric characters (like "-", "_", ",", ".")
    t_clean = re.sub(r'^[\-\_\,\:\s]+', '', t_clean)
    t_clean = re.sub(r'[\-\_\,\:\s]+$', '', t_clean)

    # Clean double spaces
    t_clean = re.sub(r'\s+', ' ', t_clean)

    # Proper Title Case if lowercase
    if t_clean.islower() or t_clean.isupper():
        t_clean = t_clean.title()

    return t_clean.strip()

# Test cases
test_dates = ["- 25-07-2026", "027-07-2026", "25_07-2026", "- 01_08-2026", "3/-8/-2026", "1/8/2026", "- 04_08-2026"]
test_names = ["- Sarvesh Sharma", "-  Ankit Agency", "k, Pahariya ,", "-Kapil Thakral", "farhanuddin", "- navneet"]
test_states = ["- Jodhpur", "--jaipur", "- Bikaner", "- Kota", "jaipur"]

print("--- DATE TESTS ---")
for d in test_dates:
    print(f"{repr(d)} -> {repr(clean_date_str(d))}")

print("\n--- NAME TESTS ---")
for n in test_names:
    print(f"{repr(n)} -> {repr(clean_text_str(n))}")

print("\n--- STATE TESTS ---")
for s in test_states:
    print(f"{repr(s)} -> {repr(clean_text_str(s))}")
