#!/usr/bin/env python3
"""
Facturation.net Billing Automation Script - Windows Version
Automates filling medical billing forms from CSV data

UPDATED: Now creates separate claims when Activity Sector changes for the same HIN
UPDATED 2026-12-27: Also enters on-call stipends (19261, 19262) and trainee teaching
(19700, 19701, 19702, 19703). These have no patient, so HIN stays blank.
"""

import re
import time
import unicodedata
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import Select
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
import logging
import os
from datetime import datetime

# On-call and teaching claims: stop before saving each one so you can check the screen.
# Once you trust it, change True to False and they save by themselves like patient claims.
CHECK_BEFORE_SAVING = True

ONCALL_CODES = ['19261', '19262']                      # weekday, weekend
TEACHING_CODES = ['19700', '19701', '19702', '19703']  # AM/PM residents only, AM/PM with an extern
# Facturation.net already shows this first character of the trainee number, so it isn't typed again
ID_PREFIX = {'student': 'E', 'resident': '5'}
KIND_NAMES = {'oncall': 'ON CALL', 'teaching': 'TEACHING'}

# Set up logging: a NEW log file for every run, in a "logs" folder next to your CSV,
# named with the date and time, e.g. logs\automation_log_2026-12-20_2258.txt
os.makedirs('logs', exist_ok=True)
LOG_FILE = os.path.join('logs', f"automation_log_{datetime.now():%Y-%m-%d_%H%M}.txt")


class ShortErrors(logging.Filter):
    """Cut Selenium's long technical dump (Session info / Stacktrace) down to the useful first part."""
    def filter(self, record):
        msg = record.getMessage()
        for marker in ('\n  (Session info', '\nStacktrace:'):
            if marker in msg:
                msg = msg.split(marker)[0]
        record.msg, record.args = msg, ()
        return True


logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logging.getLogger().addFilter(ShortErrors())


def plain(text):
    """Lower case, no accents, single spaces - so labels and list choices compare reliably."""
    text = unicodedata.normalize('NFD', str(text or ''))
    text = ''.join(ch for ch in text if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[\s:*]+', ' ', text).strip().lower()


# Finds the box or dropdown that belongs to a label. Arguments: label texts, "look after this element", want a dropdown
FIND_FIELD_JS = r"""
var labels = arguments[0], after = arguments[1], wantList = arguments[2];
function norm(s){return (s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[\s:*]+/g,' ').trim().toLowerCase();}
function vis(e){var r=e.getBoundingClientRect();return r.width>0&&r.height>0&&getComputedStyle(e).visibility!=='hidden';}
function follows(a,b){return !!(a.compareDocumentPosition(b)&4);}
function own(e){var t='';e.childNodes.forEach(function(n){if(n.nodeType===3)t+=n.textContent;});return norm(t);}
function isList(e){return e.tagName==='SELECT'||e.getAttribute('role')==='combobox'||/_I$/.test(e.id)||e.readOnly;}
var nodes=[].slice.call(document.querySelectorAll('label,span,td,th,div,b,strong,p,legend,h2,h3,h4,h5,h6,a'))
  .filter(function(e){return own(e)&&vis(e)&&(!after||follows(after,e));});
var found=nodes.filter(function(e){return labels.indexOf(own(e))>=0;});
if(!found.length)found=nodes.filter(function(e){var t=own(e);return labels.some(function(l){return t.indexOf(l)===0&&t.length<=l.length+15&&t.indexOf('type',l.length)<0;});});
for(var i=0;i<found.length;i++){
  var lab=found[i], l=lab.closest('label'), f=l&&l.htmlFor;
  if(f){var c=document.getElementById(f)||document.getElementById(f+'_I');
    if(c&&/^(INPUT|SELECT|TEXTAREA)$/.test(c.tagName)&&c.type!=='hidden'&&vis(c))return c;}
  var node=lab;
  for(var up=0;up<5&&node.parentElement&&node.parentElement!==document.body;up++){
    node=node.parentElement;
    var ctl=[].slice.call(node.querySelectorAll('input:not([type=hidden]):not([type=button]):not([type=submit]),select,textarea'))
      .filter(function(e){return vis(e)&&follows(lab,e);});
    if(wantList){var d=ctl.filter(isList);if(d.length)return d[0];}
    if(ctl.length)return ctl[0];
  }
}
return null;
"""

# Lists the choices currently showing in an open dropdown or autocomplete
OPEN_CHOICES_JS = r"""
function vis(e){var r=e.getBoundingClientRect();return r.width>0&&r.height>0&&getComputedStyle(e).visibility!=='hidden';}
var q='.ui-menu-item,.ui-autocomplete li,[class*="dxeListBoxItem"],[role="option"],.select2-results__option,.tt-suggestion,.autocomplete-suggestion,.dropdown-menu li';
var all=[].slice.call(document.querySelectorAll(q)).filter(function(e){return e.tagName!=='OPTION'&&vis(e)&&e.textContent.trim();});
return all.filter(function(e){return !all.some(function(o){return o!==e&&e.contains(o);});});
"""

# Describes the fields on screen WITHOUT the values typed in them, so the list is safe to share
DESCRIBE_FIELDS_JS = r"""
function vis(e){var r=e.getBoundingClientRect();return r.width>0&&r.height>0;}
var out=[];
document.querySelectorAll('label,span.dx-vam,input:not([type=hidden]),select,textarea,button').forEach(function(e){
  if(!vis(e))return;
  var line='<'+e.tagName.toLowerCase()+'> id='+e.id+' name='+(e.getAttribute('name')||'')+' class='+(e.getAttribute('class')||'');
  if(e.tagName==='LABEL')line+=' for='+e.htmlFor+' text='+e.textContent.trim().slice(0,80);
  if(e.tagName==='SPAN')line+=' text='+e.textContent.trim().slice(0,80);
  if(e.tagName==='SELECT'&&e.options.length<=25&&!/physician|doctor|patient/i.test(e.id+e.name))
    line+=' choices='+[].map.call(e.options,function(o){return o.text.trim();}).join(' | ');
  out.push(line);
});
return out.join('\n');
"""


class FacturationAutomation:
    def __init__(self, csv_file):
        """Initialize the automation with CSV data"""
        self.csv_file = csv_file
        self.driver = None
        self.wait = None

    def setup_driver(self):
        """Setup Chrome driver - opens fresh browser window"""
        try:
            logging.info("Starting Chrome browser...")
            service = Service(ChromeDriverManager().install())
            
            # Simple Chrome options without profile
            options = webdriver.ChromeOptions()
            options.add_argument('--start-maximized')
            options.add_argument('--disable-blink-features=AutomationControlled')
            options.add_experimental_option('excludeSwitches', ['enable-logging', 'enable-automation'])
            options.add_experimental_option('useAutomationExtension', False)
            # Keep the Chrome window open after the script ends, so the last screen can be checked
            options.add_experimental_option('detach', True)
            
            self.driver = webdriver.Chrome(service=service, options=options)
            self.wait = WebDriverWait(self.driver, 10)
            
            logging.info("Chrome browser started successfully")
            
            # Navigate to Facturation.net automatically
            logging.info("Navigating to Facturation.net...")
            self.driver.get("https://solutions.facturation.net/FacturationWeb/")
            logging.info("✓ Navigated to Facturation.net")
            
            logging.info("")
            logging.info("=" * 60)
            logging.info("ACTION REQUIRED:")
            logging.info("1. Log into Facturation.net in the Chrome window")
            logging.info("2. Navigate to the billing form (Create Act Claim)")
            logging.info("3. Come back here and press Enter to start automation")
            logging.info("=" * 60)
            input("\nPress Enter when you're ready to start...")
            
        except Exception as e:
            logging.error(f"Failed to setup Chrome driver: {e}")
            raise

    def normalize_dates(self, df):
        """Turn every Claim_Date and HospDate into YYYY-MM-DD, or stop with a clear error.

        Accepts 2026-12-14, 2026/12/14, '2026-12-14 00:00:00', and slash dates like 12/14/2026.
        For slash dates the order (month/day or day/month) is worked out from the whole file:
        a value like 12/14/2026 can only be month/day. If every slash date could be either
        (e.g. only 12/05/2026), the script stops rather than guess, because a wrong guess
        would bill the wrong day.
        """
        date_cols = [c for c in ['Claim_Date', 'HospDate'] if c in df.columns]
        if not date_cols:
            return
        slash_re = r'^(\d{1,2})[/.](\d{1,2})[/.](\d{4})$'
        iso_re = r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$'

        # Work out month/day order from all slash dates in the file
        all_vals = pd.concat([df[c].dropna().astype(str).str.strip() for c in date_cols])
        slash_parts = all_vals.str.extract(slash_re).dropna().astype(int)
        order = None
        if len(slash_parts) > 0:
            first_over_12 = bool((slash_parts[0] > 12).any())
            second_over_12 = bool((slash_parts[1] > 12).any())
            if first_over_12 and second_over_12:
                raise Exception("ERROR: The CSV mixes day/month and month/day dates. "
                                "Format the date columns as yyyy-mm-dd in Excel and save the CSV again.")
            elif second_over_12:
                order = 'MDY'
            elif first_over_12:
                order = 'DMY'
            else:
                examples = ", ".join(all_vals[all_vals.str.match(slash_re)].unique()[:3])
                raise Exception(f"ERROR: Can't tell if dates like {examples} are month/day or day/month. "
                                "Format the date columns as yyyy-mm-dd in Excel and save the CSV again.")
            logging.info(f"Dates in the CSV are written {'month/day/year' if order == 'MDY' else 'day/month/year'} - converting to YYYY-MM-DD")

        bad = []
        for col in date_cols:
            def convert(v):
                if pd.isna(v):
                    return v
                s = str(v).strip()
                m = pd.Series([s]).str.extract(iso_re).iloc[0]
                if m.notna().all():
                    y, mo, d = int(m[0]), int(m[1]), int(m[2])
                else:
                    m = pd.Series([s]).str.extract(slash_re).iloc[0]
                    if m.isna().any():
                        bad.append(f"{col} '{s}'")
                        return v
                    a, b, y = int(m[0]), int(m[1]), int(m[2])
                    mo, d = (a, b) if order == 'MDY' else (b, a)
                try:
                    return datetime(y, mo, d).strftime('%Y-%m-%d')
                except ValueError:
                    bad.append(f"{col} '{s}'")
                    return v
            df[col] = df[col].apply(convert)
        if bad:
            raise Exception(f"ERROR: These dates couldn't be read - use YYYY-MM-DD: {', '.join(bad[:10])}")

    def dismiss_alert(self):
        """Close a browser alert popup (e.g. 'Callback request failed') if one is open."""
        try:
            alert = self.driver.switch_to.alert
            text = alert.text
            alert.accept()
            logging.warning(f"Closed a website alert: {text}")
            time.sleep(1)
        except Exception:
            pass

    def check_special_rows(self, special):
        """Check the on-call and teaching rows. Stops with a clear list of what to fix."""
        problems = []
        trainee_types = []
        for idx, row in special.iterrows():
            line = f"CSV row {idx + 2} ({row['Act_Code']})"
            trainee = pd.NA
            for col in ['Claim_Date', 'Locale', 'Activity_Sector']:
                if pd.isna(row[col]):
                    problems.append(f"{line}: {col} is missing")
            if pd.notna(row['HIN']):
                problems.append(f"{line}: has a patient HIN, but on-call and teaching codes are billed without a patient")
            if row['Claim_Kind'] == 'oncall':
                if pd.isna(row['Start_Time']):
                    problems.append(f"{line}: Start_Time is missing")
                if pd.notna(row['Claim_Date']):
                    weekend = datetime.strptime(row['Claim_Date'], '%Y-%m-%d').weekday() >= 5
                    if weekend != (row['Act_Code_Base'] == '19262'):
                        logging.warning(f"{line}: {row['Claim_Date']} is a {'weekend' if weekend else 'weekday'} - "
                                        "fine for a holiday, otherwise check the code")
            else:
                text = plain(row['Trainee_Type'] if pd.notna(row['Trainee_Type']) else '')
                if 'nurse' in text or text in ('snp', 'ips'):
                    trainee = 'snp'
                elif 'resident' in text:
                    trainee = 'resident'
                elif 'student' in text or text in ('extern', 'externe'):
                    trainee = 'student'
                else:
                    problems.append(f"{line}: Trainee_Type must be 'student', 'resident' or 'snp'")
                if pd.isna(row['Trainee_ID']):
                    problems.append(f"{line}: Trainee_ID is missing")
                elif pd.notna(trainee):
                    number = str(row['Trainee_ID']).strip().upper()
                    if trainee == 'resident' and number.startswith('E'):
                        problems.append(f"{line}: Trainee_ID {number} starts with E (a student number) but Trainee_Type is resident")
                    elif number == ID_PREFIX.get(trainee):
                        problems.append(f"{line}: Trainee_ID {number} is incomplete")
            trainee_types.append(trainee)
        if problems:
            raise Exception("ERROR: Fix these on-call / teaching rows: " + "; ".join(problems))
        special['Trainee_Type'] = trainee_types

        # One claim per day (and per trainee, for teaching)
        def claim_name(row):
            name = f"{KIND_NAMES[row['Claim_Kind']]} {row['Claim_Date']}, locale {row['Locale']}"
            if row['Claim_Kind'] == 'teaching':
                name += f", {row['Trainee_Type']} {row['Trainee_ID']}"
            return name
        special['Claim_Key'] = special.apply(claim_name, axis=1)
        logging.info(f"✓ Checked {len(special)} on-call / teaching rows")
        return special

    def read_csv(self):
        """Read and group CSV data by HIN AND Activity Sector"""
        try:
            # Read every column as text to preserve leading zeros (and avoid "3.0" style numbers)
            df = pd.read_csv(self.csv_file, dtype=str)

            # Accept column names regardless of capital letters (e.g. "Activity_sector", "Hospdate")
            column_names = {
                'hin': 'HIN',
                'mrn': 'MRN',
                'locale': 'Locale',
                'activity_sector': 'Activity_Sector',
                'hospdate': 'HospDate',
                'claim_date': 'Claim_Date',
                'act_code': 'Act_Code',
                'start_time': 'Start_Time',
                'referring_professional': 'Referring_Professional_ID',
                'referring_professional_id': 'Referring_Professional_ID',
                'trainee_type': 'Trainee_Type',
                'trainee_id': 'Trainee_ID',
            }
            df.columns = [column_names.get(str(c).strip().lower(), str(c).strip()) for c in df.columns]

            # Trim spaces; treat empty cells as blank
            for col in df.columns:
                df[col] = df[col].astype(object).where(df[col].notna(), pd.NA)
                df[col] = df[col].map(lambda v: v if pd.isna(v) else str(v).strip())
            df = df.replace('', pd.NA)

            # Columns that only some files have
            for col in ['HospDate', 'Start_Time', 'Referring_Professional_ID', 'Trainee_Type', 'Trainee_ID']:
                if col not in df.columns:
                    df[col] = pd.Series(pd.NA, index=df.index, dtype=object)

            # Clean up "3.0" style numbers that Excel sometimes writes
            for col in ['Locale', 'Activity_Sector', 'Trainee_ID']:
                if col in df.columns:
                    df[col] = df[col].map(lambda v: v if pd.isna(v) else re.sub(r'\.0$', '', v))

            # Clean up any apostrophes from text formatting
            for col in ['Referring_Professional_ID', 'Trainee_ID']:
                df[col] = df[col].map(lambda v: v if pd.isna(v) else v.replace("'", ""))

            # Remove completely blank rows
            df = df.dropna(how='all')

            if 'HIN' not in df.columns:
                df['HIN'] = pd.Series(pd.NA, index=df.index, dtype=object)
            df['HIN'] = df['HIN'].map(lambda v: v if pd.isna(v) else v.upper().replace(' ', ''))

            # Fill missing HIN from other rows with the same MRN
            if 'MRN' in df.columns:
                df['MRN'] = df['MRN'].map(lambda v: v if pd.isna(v) else v.upper().replace(' ', ''))
                known = df.dropna(subset=['MRN', 'HIN'])

                # Stop if one MRN has two different HINs - can't tell which is right
                conflicts = known.groupby('MRN')['HIN'].nunique()
                conflicts = conflicts[conflicts > 1]
                if len(conflicts) > 0:
                    details = "; ".join(
                        f"MRN {mrn}: {', '.join(sorted(known[known['MRN'] == mrn]['HIN'].unique()))}"
                        for mrn in conflicts.index
                    )
                    raise Exception(f"ERROR: These MRNs have more than one different HIN - fix the CSV: {details}")

                hin_by_mrn = known.drop_duplicates('MRN').set_index('MRN')['HIN'].to_dict()
                missing = df['HIN'].isna() & df['MRN'].notna()
                filled_count = int(missing.sum())
                if filled_count > 0:
                    df.loc[missing, 'HIN'] = [hin_by_mrn.get(m, pd.NA) for m in df.loc[missing, 'MRN']]

                # Stop if any MRN never has an HIN on any row
                still_missing = df['HIN'].isna() & df['MRN'].notna()
                if still_missing.any():
                    mrns = sorted(df.loc[still_missing, 'MRN'].unique())
                    raise Exception(f"ERROR: No HIN found on any row for these MRNs - add the HIN to at least one row for each: {', '.join(mrns)}")

                if filled_count > 0:
                    logging.info(f"✓ Filled in {filled_count} missing HINs from other rows with the same MRN")

            # Convert dates to YYYY-MM-DD (Excel often saves them as 12/14/2026)
            self.normalize_dates(df)

            # Base act code (remove # suffix if present), and what kind of claim each row is
            df['Act_Code_Base'] = df['Act_Code'].map(lambda v: '' if pd.isna(v) else str(v).split('#')[0].strip())
            df['Claim_Kind'] = df['Act_Code_Base'].map(
                lambda c: 'oncall' if c in ONCALL_CODES else 'teaching' if c in TEACHING_CODES else 'patient')

            # On-call and teaching rows have no patient, so they get their own checks
            special = df[df['Claim_Kind'] != 'patient'].copy()
            df = df[df['Claim_Kind'] == 'patient'].copy()
            if len(special) > 0:
                special = self.check_special_rows(special)

            # Remove rows missing critical fields (HIN, Act_Code, Start_Time, Claim_Date)
            initial_count = len(df)
            df = df.dropna(subset=['HIN', 'Act_Code', 'Start_Time', 'Claim_Date'])
            removed_count = initial_count - len(df)
            
            if removed_count > 0:
                logging.info(f"Skipped {removed_count} incomplete/blank rows")
            
            if len(df) == 0 and len(special) == 0:
                raise Exception("No valid data rows found in CSV!")
            
            # VALIDATION 1: Auto-fill missing HospDate for Activity Sector 3 or 16 (per HIN)
            logging.info("Checking Activity Sectors 3 and 16 for Hospitalization Dates...")
            sector_3_16 = df[df['Activity_Sector'].astype(str).isin(['3', '16'])]
            if len(sector_3_16) > 0:
                missing_hospdate = sector_3_16[sector_3_16['HospDate'].isna()]
                if len(missing_hospdate) > 0:
                    # Auto-fill missing HospDate with forward fill WITHIN each HIN group
                    logging.info(f"Auto-filling {len(missing_hospdate)} missing HospDate values (per HIN)...")
                    df['HospDate'] = df.groupby('HIN')['HospDate'].ffill()
                    
                    # Check if there are still missing values (i.e., no previous value to fill from within same HIN)
                    sector_3_16_after = df[df['Activity_Sector'].astype(str).isin(['3', '16'])]
                    still_missing = sector_3_16_after[sector_3_16_after['HospDate'].isna()]
                    if len(still_missing) > 0:
                        error_rows = still_missing.index.tolist()
                        error_hins = still_missing['HIN'].tolist()
                        raise Exception(f"ERROR: Activity Sector 3 or 16 requires HospDate and no previous value found for these patients! Missing in rows {error_rows} (HIINs: {error_hins})")
                    
                    logging.info("✓ HospDate auto-fill completed successfully (per HIN)")
            
            # VALIDATION 2: Check Referring Professional IDs start with "1" (only for codes that require it)
            logging.info("Validating Referring Professional IDs for act codes 9108, 9160, 9170...")
            
            # Filter rows that require referring professional (9108, 9160, 9170)
            requires_ref = df[df['Act_Code_Base'].isin(['9108', '9160', '9170'])]
            
            if len(requires_ref) > 0:
                # Check if Referring_Professional_ID is missing or empty
                missing_refs = requires_ref[requires_ref['Referring_Professional_ID'].isna()]
                if len(missing_refs) > 0:
                    error_rows = missing_refs.index.tolist()
                    error_codes = missing_refs['Act_Code'].tolist()
                    raise Exception(f"ERROR: Act codes 9108, 9160, 9170 require Referring_Professional_ID! Missing in rows {error_rows} (Act codes: {error_codes})")
                
                # Check if provided IDs start with "1"
                invalid_refs = requires_ref[
                    ~requires_ref['Referring_Professional_ID'].astype(str).str.startswith('1')
                ]
                if len(invalid_refs) > 0:
                    error_rows = invalid_refs.index.tolist()
                    error_values = invalid_refs['Referring_Professional_ID'].tolist()
                    raise Exception(f"ERROR: Referring Professional IDs must start with '1'! Invalid in rows {error_rows}: {error_values}")
                
                logging.info(f"✓ Validated {len(requires_ref)} referring professional IDs")
            
            logging.info("✓ All validations passed")
            
            total_patients = df['HIN'].nunique()

            # Patients first, then on-call and teaching
            df['Claim_Key'] = df['HIN']
            if len(special) > 0:
                df = pd.concat([df, special]) if len(df) > 0 else special

            # UPDATED: Group by BOTH HIN and Activity_Sector to create separate claims
            # (on-call and teaching use their own name in place of the HIN)
            grouped = df.groupby(['Claim_Key', 'Activity_Sector'], sort=False)
            
            logging.info(f"Loaded {len(df)} line items")
            logging.info(f"Creating {len(grouped)} separate claims")
            logging.info(f"Covering {total_patients} unique patients")
            
            return grouped
        except Exception as e:
            logging.error(f"Failed to read CSV: {e}")
            raise

    def wait_and_click(self, by, value, timeout=10):
        """Wait for element and click it"""
        try:
            element = WebDriverWait(self.driver, timeout).until(
                EC.element_to_be_clickable((by, value))
            )
            
            # Wait for any modal overlays to disappear
            time.sleep(0.3)
            try:
                # Check if there's a modal backdrop blocking clicks
                modals = self.driver.find_elements(By.CLASS_NAME, "dxpcModalBackLite_MaterialFacturation")
                for modal in modals:
                    if modal.is_displayed():
                        # Wait for modal to disappear
                        WebDriverWait(self.driver, 5).until(
                            EC.invisibility_of_element(modal)
                        )
            except:
                pass
            
            element.click()
            time.sleep(0.5)
            return True
        except TimeoutException:
            logging.warning(f"Timeout waiting for element: {value}")
            return False

    def wait_and_send_keys(self, by, value, keys, clear_first=True):
        """Wait for element and send keys"""
        try:
            element = WebDriverWait(self.driver, 10).until(
                EC.presence_of_element_located((by, value))
            )
            if clear_first:
                element.clear()
            element.send_keys(keys)
            time.sleep(0.3)
            return True
        except TimeoutException:
            logging.warning(f"Timeout waiting for element: {value}")
            return False

    def select_dropdown(self, element_id, visible_text):
        """Select option from dropdown by visible text"""
        try:
            dropdown = Select(self.driver.find_element(By.ID, element_id))
            dropdown.select_by_visible_text(visible_text)
            time.sleep(0.3)
            return True
        except Exception as e:
            logging.warning(f"Failed to select dropdown option: {e}")
            return False

    def select_locale(self, locale_number):
        """Select locale - handles both HTML select and DevExpress combo box"""
        # Clean the locale number (handle Excel artifacts like "1.0")
        locale_str = str(locale_number).split('.')[0].strip()
        
        locale_map = {
            '1': '0803X - SITE GLEN',
            '2': '0018X - HOPITAL GENERAL DE MONTREAL',
            '3': '0019X - HOPITAL NEUROLOGIQUE DE MONTREAL',
            '4': '0028X - HOPITAL DE LACHINE'
        }
        
        locale_text = locale_map.get(locale_str)
        if not locale_text:
            logging.error(f"Invalid locale number: {locale_number}. Must be 1, 2, 3, or 4")
            return False
        
        try:
            # Method 1: Try standard HTML select
            try:
                dropdown = Select(self.driver.find_element(By.ID, "FacilityId"))
                dropdown.select_by_visible_text(locale_text)
                logging.info(f"Selected Locale via HTML select: {locale_text}")
                time.sleep(0.3)
                return True
            except:
                pass
            
            # Method 2: DevExpress combo box - click the input, type the number, select from dropdown
            try:
                # Find the input field
                locale_input = self.driver.find_element(By.ID, "FacilityId")
                
                # Click to open dropdown
                locale_input.click()
                time.sleep(0.5)
                
                # Type the locale number
                locale_input.clear()
                locale_input.send_keys(locale_str)
                time.sleep(0.5)
                
                # Press Enter or Tab to select
                locale_input.send_keys(Keys.ENTER)
                time.sleep(0.3)
                
                logging.info(f"Selected Locale via DevExpress combo: {locale_str}")
                return True
            except:
                pass
            
            # Method 3: Find and click the dropdown button, then select from list
            try:
                # Look for dropdown button next to the input
                dropdown_btn = self.driver.find_element(By.XPATH, 
                    "//td[@id='FacilityId_B-1']//td[@class='dxic']")
                dropdown_btn.click()
                time.sleep(0.5)
                
                # Find and click the matching option
                option = self.driver.find_element(By.XPATH,
                    f"//td[contains(text(), '{locale_str} - ') or contains(text(), '{locale_text}')]")
                option.click()
                time.sleep(0.3)
                
                logging.info(f"Selected Locale via DevExpress dropdown: {locale_text}")
                return True
            except:
                pass
            
            logging.error(f"Failed to select locale {locale_number} using any method")
            return False
            
        except Exception as e:
            logging.error(f"Error selecting locale: {e}")
            return False

    def select_activity_sector(self, sector_number):
        """Select activity sector - handles both HTML select and DevExpress combo box"""
        # Clean the sector number (handle Excel artifacts like "16.0", "3.0")
        sector_str = str(sector_number).split('.')[0].strip()
        
        valid_sectors = ['1', '3', '16', '35']
        if sector_str not in valid_sectors:
            logging.error(f"Invalid activity sector number: {sector_number}. Must be 1, 3, 16, or 35")
            return False
        
        try:
            # Method 1: Try standard HTML select with value
            try:
                dropdown = Select(self.driver.find_element(By.ID, "ActivitySectorId"))
                dropdown.select_by_value(sector_str)
                
                # Verify selection
                selected_option = dropdown.first_selected_option
                selected_value = selected_option.get_attribute('value')
                logging.info(f"Selected Activity Sector via HTML select: {selected_value} - {selected_option.text}")
                time.sleep(0.3)
                return True
            except:
                pass
            
            # Method 2: DevExpress combo box - click input, type number, select from dropdown
            try:
                # Find the input field
                sector_input = self.driver.find_element(By.ID, "ActivitySectorId")
                
                # Click to focus/open dropdown
                sector_input.click()
                time.sleep(0.5)
                
                # Clear and type the sector number
                sector_input.clear()
                sector_input.send_keys(sector_str)
                time.sleep(0.5)
                
                # Press Enter to select
                sector_input.send_keys(Keys.ENTER)
                time.sleep(0.3)
                
                logging.info(f"Selected Activity Sector via DevExpress combo: {sector_str}")
                return True
            except:
                pass
            
            # Method 3: Click dropdown button, find option by text starting with sector number
            try:
                # Look for dropdown button
                dropdown_btn = self.driver.find_element(By.XPATH,
                    "//td[@id='ActivitySectorId_B-1']//td[@class='dxic']")
                dropdown_btn.click()
                time.sleep(0.5)
                
                # Find option that starts with the sector number
                option = self.driver.find_element(By.XPATH,
                    f"//td[starts-with(text(), '{sector_str}-') or starts-with(text(), '{sector_str} -')]")
                option.click()
                time.sleep(0.3)
                
                logging.info(f"Selected Activity Sector via DevExpress dropdown: {sector_str}")
                return True
            except:
                pass
            
            # Method 4: Brute force - find any input/select with ActivitySectorId and try all approaches
            try:
                element = self.driver.find_element(By.ID, "ActivitySectorId")
                
                # Try sending keys directly
                element.click()
                element.clear()
                element.send_keys(sector_str)
                element.send_keys(Keys.TAB)
                time.sleep(0.5)
                
                logging.info(f"Selected Activity Sector via direct input: {sector_str}")
                return True
            except:
                pass
            
            logging.error(f"Failed to select activity sector {sector_number} using any method")
            return False
            
        except Exception as e:
            logging.error(f"Error selecting activity sector: {e}")
            return False

    def click_additional_information_tab(self):
        """Open the Additional Information tab.

        A normal mouse-style click gets blocked by the page ("element click intercepted"),
        so click it with JavaScript, the same way the Line number tab is clicked.
        """
        tab_clicked = self.driver.execute_script("""
            var spans = document.querySelectorAll('span.dx-vam');
            for (var i = 0; i < spans.length; i++) {
                if (spans[i].textContent.trim().toLowerCase() === 'additional information') {
                    var target = spans[i].closest('a') || spans[i];
                    target.scrollIntoView({block: 'center'});
                    target.click();
                    return true;
                }
            }
            return false;
        """)
        if not tab_clicked:
            raise Exception("Additional Information tab not found")
        time.sleep(1)
        logging.info("Clicked Additional Information tab (JavaScript)")

    # ---------- on-call and teaching ----------

    def find_field(self, what, labels, after=None, want_list=False, timeout=10):
        """Find the box or dropdown next to a label on the Additional Information tab"""
        end = time.time() + timeout
        while time.time() < end:
            field = self.driver.execute_script(FIND_FIELD_JS, [plain(l) for l in labels], after, want_list)
            if field is not None and field.is_enabled():
                return field
            time.sleep(0.5)
        raise Exception(f"Couldn't find the '{what}' field")

    def click_choice(self, element):
        """Click an item in an open list"""
        try:
            element.click()
        except Exception:
            self.driver.execute_script("""
                var el = arguments[0];
                ['mousedown', 'mouseup', 'click'].forEach(function(t) {
                    el.dispatchEvent(new MouseEvent(t, {bubbles: true}));
                });
            """, element)
        time.sleep(0.7)

    def best_match(self, what, texts, wanted):
        """Return the position of the one matching text. Each entry in wanted is tried in turn.
        Returns None if nothing matches; stops if several do, rather than guess."""
        cleaned = [plain(t) for t in texts]
        for phrase in wanted:
            exact = [i for i, t in enumerate(cleaned) if t == plain(phrase)]
            if exact:
                return exact[0]
        for phrase in wanted:
            words = plain(phrase).split()
            hits = [i for i, t in enumerate(cleaned) if all(w in t for w in words)]
            if len(hits) == 1:
                return hits[0]
            if len(hits) > 1:
                raise Exception(f"'{what}' has several similar choices: {', '.join(texts[i] for i in hits[:6])}")
        return None

    def pick_open_choice(self, what, wanted, timeout=8):
        """Wait for a list to open, then click the matching item"""
        end = time.time() + timeout
        texts = []
        while time.time() < end:
            try:
                items = self.driver.execute_script(OPEN_CHOICES_JS) or []
                texts = [i.text.strip() for i in items]
                pos = self.best_match(what, texts, wanted)
                if pos is not None:
                    self.click_choice(items[pos])
                    return texts[pos]
            except Exception as e:
                if 'similar choices' in str(e):
                    raise
            time.sleep(0.5)
        raise Exception(f"'{what}': no choice matching '{wanted[0]}'. Choices seen: {', '.join(texts[:10]) or 'none'}")

    def choose_from_dropdown(self, what, field, wanted):
        """Pick a dropdown choice - handles HTML selects and DevExpress combo boxes"""
        self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", field)
        time.sleep(0.2)
        if field.tag_name.lower() == 'select':
            dropdown = Select(field)
            texts = [o.text.strip() for o in dropdown.options]
            pos = self.best_match(what, texts, wanted)
            if pos is None:
                raise Exception(f"'{what}': no choice matching '{wanted[0]}'. Choices: {', '.join(texts[:15])}")
            dropdown.select_by_index(pos)
            time.sleep(0.7)
            chosen = texts[pos]
        else:
            field_id = field.get_attribute('id') or ''
            opened = False
            if field_id.endswith('_I'):
                buttons = self.driver.find_elements(By.ID, field_id[:-2] + '_B-1')
                if buttons:
                    self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", buttons[0])
                    try:
                        buttons[0].click()
                        opened = True
                    except Exception:
                        pass
            if not opened:
                self.driver.execute_script("arguments[0].focus(); arguments[0].click();", field)
            chosen = self.pick_open_choice(what, wanted)
        logging.info(f"Selected {what}: {chosen}")

    def save_field_list(self):
        """When a field can't be found, write down what fields are on screen (no typed values)"""
        try:
            path = os.path.join('logs', f"form_fields_{datetime.now():%Y-%m-%d_%H%M%S}.txt")
            with open(path, 'w', encoding='utf-8') as f:
                f.write(self.driver.execute_script(DESCRIBE_FIELDS_JS))
            logging.error(f"Saved a list of the form's fields to {os.path.abspath(path)}")
        except Exception as e:
            logging.warning(f"Couldn't save the list of fields: {e}")

    def fill_teaching_info(self, trainee_type, trainee_id):
        """Fill the Additional Information tab for a teaching claim"""
        try:
            self.click_additional_information_tab()

            # 1. Reference location type
            type_field = self.find_field('Reference location type',
                                         ['Reference location type', 'Type of reference location'], want_list=True)
            self.choose_from_dropdown('Reference location type', type_field, ['Affiliated University'])

            # 2. Reference location: type McGill, then pick it from the suggestions
            place = self.find_field('Reference location', ['Reference location'])
            if place.tag_name.lower() == 'select':
                self.choose_from_dropdown('Reference location', place, ['McGill University'])
            else:
                self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'}); arguments[0].focus();", place)
                place.clear()
                place.send_keys("McGill")
                chosen = self.pick_open_choice('Reference location', ['McGill University', 'Universite McGill'])
                logging.info(f"Selected Reference location: {chosen}")
                if 'mcgill' not in plain(place.get_attribute('value')):
                    logging.warning("The Reference location box doesn't show McGill - check it on screen")

            # 3. Information on a person other than a patient
            person = self.find_field('Information on a person other than a patient',
                                     ['Information on a person other than a patient',
                                      'Information on a person other than the patient',
                                      'Information about a person other than a patient'], want_list=True)
            wanted = {
                'student': ['Student'],
                'resident': ['Resident'],
                'snp': ['Specialized nurse practitioner', 'Nurse practitioner'],
            }[trainee_type]
            self.choose_from_dropdown('Information on a person other than a patient', person, wanted)

            # 4. Identification number (find the dropdown again: the page may have redrawn it)
            person = self.find_field('Information on a person other than a patient',
                                     ['Information on a person other than a patient',
                                      'Information on a person other than the patient',
                                      'Information about a person other than a patient'], want_list=True)
            number = self.find_field('Identification number',
                                     ['Identification number', 'Identification no', 'ID number'], after=person)
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'}); arguments[0].focus();", number)
            time.sleep(1)  # let the page put in its own first character (E or 5)

            def letters_digits(text):
                return re.sub(r'[^A-Za-z0-9]', '', text or '').upper()
            prefix = ID_PREFIX.get(trainee_type, '')
            to_type = letters_digits(trainee_id)
            if prefix and to_type.startswith(prefix):
                to_type = to_type[len(prefix):]
            # Keep a pre-filled E or 5 that sits inside the box; clear anything else
            if letters_digits(number.get_attribute('value')) != prefix:
                number.clear()
            number.send_keys(Keys.END)
            number.send_keys(to_type)
            time.sleep(0.3)
            shown = number.get_attribute('value')
            if letters_digits(shown) not in (to_type, prefix + to_type):
                raise Exception(f"Identification number field shows '{shown}', expected '{prefix + to_type}'")
            logging.info(f"Filled Identification number: typed {to_type}" + (f" after the pre-filled {prefix}" if prefix else ""))
        except Exception:
            self.save_field_list()
            raise

    def fill_special_info(self, claim_data):
        """Fill the top of an on-call or teaching claim: Locale and Activity Sector, no patient"""
        row = claim_data.iloc[0]
        if not self.select_locale(str(row['Locale'])):
            raise Exception("Failed to select Locale")
        if not self.select_activity_sector(str(row['Activity_Sector'])):
            raise Exception("Failed to select Activity Sector")
        time.sleep(0.5)
        if row['Claim_Kind'] == 'teaching':
            self.fill_teaching_info(str(row['Trainee_Type']), str(row['Trainee_ID']))
        logging.info(f"{KIND_NAMES[row['Claim_Kind']]} info filled successfully (no patient)")
        time.sleep(1)

    def confirm_before_saving(self, name):
        """Let the person check an on-call or teaching claim before it is saved"""
        if not CHECK_BEFORE_SAVING:
            return
        print("\n" + "-" * 60)
        print(f"CHECK THIS CLAIM IN CHROME: {name}")
        print("Look at the act code, date, locale, sector and (for teaching) Additional Information.")
        print("Don't click Save yourself - the script does it.")
        answer = input("Press Enter to SAVE it, or type S then Enter to SKIP it: ")
        if answer.strip():
            raise Exception("Skipped by you before saving")

    # ---------- patients ----------

    def fill_patient_info(self, patient_data):
        """Fill patient-level fields (HIN, Locale, Activity Sector)"""
        row = patient_data.iloc[0]
        
        # Store values we'll need BEFORE switching to iframe (to avoid stale element reference)
        hin_value = str(row['HIN'])
        activity_sector_value = str(row['Activity_Sector'])
        locale_value = str(row['Locale'])
        
        logging.info(f"Filling patient info for HIN: {hin_value}, Activity Sector: {activity_sector_value}")
        
        # Fill HIN
        if not self.wait_and_send_keys(By.ID, "txtHIN", hin_value):
            raise Exception("Failed to fill HIN")
        
        # Click patient search button to open popup
        logging.info("Clicking patient search button...")
        
        # Try clicking multiple times if needed to get popup to open and stay open
        popup_opened = False
        for click_attempt in range(3):
            try:
                # Get fresh reference to button
                search_btn = self.driver.find_element(By.ID, "btnSelectPatient")
                
                # Scroll button into view
                self.driver.execute_script("arguments[0].scrollIntoView(true);", search_btn)
                time.sleep(0.5)
                
                # Try REAL mouse click using ActionChains (more like human click)
                from selenium.webdriver.common.action_chains import ActionChains
                actions = ActionChains(self.driver)
                actions.move_to_element(search_btn).click().perform()
                logging.info(f"Clicked patient search button with mouse (attempt {click_attempt + 1})")
                
                # Wait longer for popup to appear and stabilize
                time.sleep(3)
                
                # Check if popup actually appeared and is still there
                try:
                    popup_container = self.driver.find_element(By.CSS_SELECTOR, "div[id*='feedPopupControl_PW']")
                    if popup_container.is_displayed():
                        logging.info("✓ Popup container is visible")
                        
                        # Check if iframe exists
                        iframe_check = self.driver.find_element(By.ID, "feedPopupControl_CIF-1")
                        if iframe_check and iframe_check.is_displayed():
                            iframe_src = iframe_check.get_attribute('src')
                            logging.info(f"✓ Popup is open and stable, iframe src: {iframe_src[:50]}...")
                            popup_opened = True
                            break
                except:
                    logging.warning(f"Popup not detected after click attempt {click_attempt + 1}")
                    if click_attempt < 2:
                        logging.info("Trying to click again...")
                        time.sleep(1)
                    
            except Exception as e:
                logging.error(f"Error clicking search button: {e}")
                if click_attempt < 2:
                    time.sleep(1)
        
        if not popup_opened:
            logging.error("Popup did not open after multiple click attempts!")
            logging.error("MANUAL INTERVENTION NEEDED: Please click the patient search icon manually")
            logging.error("The script will wait 10 seconds for you to click it...")
            
            # Wait for user to manually click
            time.sleep(10)
            
            # Check if user opened it
            try:
                popup_container = self.driver.find_element(By.CSS_SELECTOR, "div[id*='feedPopupControl_PW']")
                iframe_check = self.driver.find_element(By.ID, "feedPopupControl_CIF-1")
                if popup_container.is_displayed() and iframe_check.is_displayed():
                    logging.info("✓ Popup opened manually - continuing...")
                    popup_opened = True
            except:
                pass
            
            if not popup_opened:
                self.driver.save_screenshot("popup_failed_to_open.png")
                raise Exception("Failed to open patient popup even with manual intervention")
        
        logging.info("Popup confirmed open, proceeding...")
        
        # Now find and verify the iframe is ready
        logging.info("Looking for patient popup iframe...")
        popup_iframe = None
        
        for attempt in range(10):  # Try for up to 10 seconds
            try:
                # Find iframe by ID
                iframe_elem = self.driver.find_element(By.ID, "feedPopupControl_CIF-1")
                
                # Check if iframe has a valid src (means it's loaded)
                iframe_src = iframe_elem.get_attribute('src')
                
                if iframe_src and 'PatientPopup' in iframe_src and iframe_elem.is_displayed():
                    # Iframe found with valid src - but wait a moment to ensure it's stable
                    logging.info(f"✓ Found popup iframe with src: {iframe_src[:80]}...")
                    time.sleep(0.5)  # Let it stabilize
                    
                    # Get fresh reference to avoid stale element
                    popup_iframe = self.driver.find_element(By.ID, "feedPopupControl_CIF-1")
                    
                    # Verify it's still there and has src
                    if popup_iframe.get_attribute('src'):
                        logging.info(f"✓ Iframe is stable (attempt {attempt + 1})")
                        break
                    
            except Exception as e:
                if attempt < 9:
                    logging.debug(f"Attempt {attempt + 1}: Iframe not ready yet ({e})")
                    time.sleep(1)
                else:
                    logging.error(f"Final attempt failed: {e}")
        
        if not popup_iframe:
            logging.error("Popup iframe never appeared with valid src!")
            self.driver.save_screenshot("popup_iframe_not_found.png")
            raise Exception("Patient popup iframe not found after 10 attempts")
        
        # Switch to iframe
        self.driver.switch_to.frame(popup_iframe)
        logging.info("✓ Switched to popup iframe")
        
        # Wait for iframe content to load
        time.sleep(2)
        
        # Verify we're still in the iframe and it has content
        try:
            # Try to find any element inside iframe to verify we have access
            body = self.driver.find_element(By.TAG_NAME, "body")
            body_text = body.text
            logging.info(f"✓ Iframe content accessible, body has {len(body_text)} chars")
        except:
            logging.error("Lost access to iframe content - popup may have closed!")
            
            # Switch back to main page
            self.driver.switch_to.default_content()
            
            # Check if popup is still visible
            try:
                popup_container = self.driver.find_element(By.ID, "feedPopupControl_PW-1")
                if not popup_container.is_displayed():
                    logging.warning("Popup closed prematurely - need to re-open it")
                    raise Exception("Popup closed before we could interact with it")
            except:
                logging.warning("Popup not found - it closed too quickly")
                raise Exception("Popup closed before we could interact with it")
        
        # Now check what type of popup we have
        logging.info("Checking popup content...")
        patient_found = False
        new_patient_form = False
        
        # Try to find Select button (existing patient)
        select_button = None
        try:
            select_button = self.driver.find_element(By.ID, "btnSelectPatient")
            if select_button and select_button.is_displayed():
                # Check if there's patient details (not just empty form)
                try:
                    details_div = self.driver.find_element(By.CSS_SELECTOR, "div.details")
                    if details_div.is_displayed():
                        patient_found = True
                        logging.info("✓ Existing patient found - Select button available")
                except:
                    pass
        except NoSuchElementException:
            pass
        
        # If no Select button, check for Save button (new patient)
        save_button = None
        if not patient_found:
            try:
                save_button = self.driver.find_element(By.ID, "btnSavePatient")
                if save_button and save_button.is_displayed():
                    new_patient_form = True
                    logging.info("✓ New patient form detected - Save button available")
            except NoSuchElementException:
                pass
        
        # Handle existing patient - just click Select
        if patient_found and select_button:
            logging.info("Clicking Select for existing patient...")
            self.driver.execute_script("arguments[0].click();", select_button)
            logging.info("✓ Clicked Select button")
            
        # Handle new patient - wait for RAMQ auto-fill, then Save, then Select
        elif new_patient_form and save_button:
            logging.info("New patient - waiting for RAMQ auto-fill...")
            
            # Wait for RAMQ to populate fields (check if LastName or FirstName gets filled)
            for wait_attempt in range(10):
                try:
                    lastname = self.driver.find_element(By.ID, "LastName").get_attribute('value')
                    firstname = self.driver.find_element(By.ID, "FirstName").get_attribute('value')
                    
                    if (lastname and len(lastname) > 0) or (firstname and len(firstname) > 0):
                        logging.info(f"✓ RAMQ auto-fill complete (waited {wait_attempt + 1} seconds)")
                        break
                except:
                    pass
                    
                time.sleep(1)
                
            # Click Save
            logging.info("Clicking Save to create patient...")
            self.driver.execute_script("arguments[0].scrollIntoView(true);", save_button)
            time.sleep(0.3)
            self.driver.execute_script("arguments[0].click();", save_button)
            logging.info("✓ Clicked Save button")
            
            # Wait a moment for save to process
            time.sleep(2)
            
            # After Save, check if Select button now appears
            try:
                select_after_save = self.driver.find_element(By.ID, "btnSelectPatient")
                if select_after_save and select_after_save.is_displayed():
                    logging.info("Select button appeared after Save - clicking it...")
                    self.driver.execute_script("arguments[0].click();", select_after_save)
                    logging.info("✓ Clicked Select after Save")
            except NoSuchElementException:
                logging.warning("No Select button after Save - patient should be auto-selected")
        else:
            logging.error("Could not determine popup type - no Select or Save button found!")
            self.driver.save_screenshot("popup_no_buttons.png")
            raise Exception("Popup has no Select or Save button")
        
        # Wait for popup to close
        time.sleep(2)
        
        # Switch back to main page
        self.driver.switch_to.default_content()
        logging.info("✓ Switched back to main page")
        
        logging.info("Patient selected successfully")
        
        # Select Locale (using stored value, not row)
        if not self.select_locale(locale_value):
            raise Exception("Failed to select Locale")
        
        # Select Activity Sector (using stored value, not row)
        if not self.select_activity_sector(activity_sector_value):
            raise Exception("Failed to select Activity Sector")
        
        time.sleep(0.5)
        
        # Check if Activity Sector requires hospitalization date (3 or 16)
        if activity_sector_value == '3' or activity_sector_value == '16':
            logging.info("Activity Sector 3 or 16 detected - filling Additional Information")
            self.click_additional_information_tab()

            # Fill Hospitalization date (row is safe to use here - we're back in main frame)
            if 'HospDate' in row and pd.notna(row['HospDate']):
                hosp_value = str(row['HospDate']).strip()
                hosp_field = WebDriverWait(self.driver, 10).until(
                    EC.presence_of_element_located((By.ID, "hospDatePicker"))
                )
                self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", hosp_field)
                time.sleep(0.3)
                try:
                    hosp_field.clear()
                    hosp_field.send_keys(hosp_value)
                except Exception as e:
                    logging.warning(f"Typing the hospitalization date failed ({e}) - setting it directly")
                    self.driver.execute_script("""
                        arguments[0].value = arguments[1];
                        arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                        arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));
                    """, hosp_field, hosp_value)
                time.sleep(0.3)
                entered = hosp_field.get_attribute('value')
                if entered != hosp_value:
                    raise Exception(f"Hospitalization date field shows '{entered}', expected '{hosp_value}'")
                logging.info(f"Filled Hospitalization date: {hosp_value}")
            else:
                logging.warning("HospDate missing for Activity Sector 3 or 16!")
        elif activity_sector_value == '1' or activity_sector_value == '35':
            # Activity Sector 1 or 35 - clear hospitalization date if it exists
            logging.info(f"Activity Sector {activity_sector_value} detected - clearing Hospitalization date if present")
            try:
                hosp_date_field = self.driver.find_element(By.ID, "hospDatePicker")
                # Clear using JavaScript
                self.driver.execute_script("arguments[0].value = '';", hosp_date_field)
                logging.info("Cleared Hospitalization date field")
            except NoSuchElementException:
                logging.info("Hospitalization date field not found - nothing to clear")
        
        logging.info("Patient info filled successfully")
        
        # Wait a bit longer to ensure all dropdowns and animations are complete
        time.sleep(1)

    def fill_start_time(self, row):
        """Fill Start Time (DevExpress time picker - use select all and replace to avoid corruption)"""
        try:
            # Convert time format from "10:00" to "1000" or "900" to "0900" (remove colon, pad if needed)
            start_time_raw = str(row['Start_Time']).replace(':', '').strip()
            
            # Pad with leading zero if only 3 digits (e.g., "900" becomes "0900")
            if len(start_time_raw) == 3 and start_time_raw.isdigit():
                start_time_raw = '0' + start_time_raw
                logging.info(f"Padded time with leading zero: {start_time_raw}")
            
            # Validate format
            if len(start_time_raw) != 4 or not start_time_raw.isdigit():
                raise Exception(f"Invalid time format: {row['Start_Time']}. Expected format like 10:00, 1000, 09:00, or 0900")
            
            logging.info(f"Attempting to fill start time: {start_time_raw} (original: {row['Start_Time']})")
            
            filled = False
            
            # Method 1: Select All (Ctrl+A) and Replace - prevents DevExpress auto-format corruption
            try:
                start_time_field = self.driver.find_element(By.ID, "txtStartTime_I")
                
                # Click to focus
                start_time_field.click()
                time.sleep(0.2)
                
                # Select all text (Ctrl+A)
                start_time_field.send_keys(Keys.CONTROL + "a")
                time.sleep(0.1)
                
                # Type all 4 digits at once to replace - this prevents auto-formatting from interfering
                start_time_field.send_keys(start_time_raw)
                time.sleep(0.3)
                
                # Verify it worked
                entered_value = start_time_field.get_attribute('value')
                if entered_value and len(entered_value) >= 4:
                    # Double-check the value is correct
                    if start_time_raw in entered_value or entered_value.replace(':', '') == start_time_raw:
                        logging.info(f"✓ Method 1: Filled start time by select-all-replace: {entered_value} (expected: {start_time_raw})")
                        filled = True
                    else:
                        logging.warning(f"Method 1: Value mismatch! Expected {start_time_raw}, got {entered_value}")
                else:
                    logging.warning(f"Method 1: Unexpected value after typing: '{entered_value}'")
                        
            except Exception as e:
                logging.warning(f"Method 1 (select-all-replace) failed: {e}")
            
            # Method 2: JavaScript direct set with readonly bypass
            if not filled:
                try:
                    result = self.driver.execute_script("""
                        var field = document.getElementById('txtStartTime_I');
                        if(!field) return 'field_not_found';
                        
                        // Temporarily disable to prevent auto-formatting
                        field.readOnly = true;
                        field.value = arguments[0];
                        field.readOnly = false;
                        
                        // Trigger events
                        field.dispatchEvent(new Event('change', { bubbles: true }));
                        field.dispatchEvent(new Event('blur', { bubbles: true }));
                        
                        return field.value.length > 0 ? 'success:' + field.value : 'value_empty';
                    """, start_time_raw)
                    
                    if 'success' in result:
                        logging.info(f"✓ Method 2: Filled start time via JavaScript: {result}")
                        filled = True
                    else:
                        logging.warning(f"Method 2 failed: {result}")
                except Exception as e:
                    logging.warning(f"Method 2 (JavaScript) failed: {e}")
            
            # Method 3: Clear with Delete then type
            if not filled:
                try:
                    start_time_field = self.driver.find_element(By.ID, "txtStartTime_I")
                    
                    # Triple-click to select all (alternative to Ctrl+A)
                    from selenium.webdriver.common.action_chains import ActionChains
                    actions = ActionChains(self.driver)
                    actions.click(start_time_field)
                    actions.click(start_time_field)
                    actions.click(start_time_field)
                    actions.perform()
                    time.sleep(0.1)
                    
                    # Type to replace
                    start_time_field.send_keys(start_time_raw)
                    time.sleep(0.3)
                    
                    entered_value = start_time_field.get_attribute('value')
                    if entered_value and len(entered_value) >= 4:
                        logging.info(f"✓ Method 3: Filled start time: {entered_value}")
                        filled = True
                except Exception as e:
                    logging.warning(f"Method 3 (triple-click) failed: {e}")
            
            if not filled:
                logging.error("All methods to fill start time failed!")
                self.driver.save_screenshot("start_time_failed.png")
                raise Exception("Could not fill start time field with any method")
                
        except Exception as e:
            logging.error(f"Failed to fill start time: {e}")
            raise Exception("Failed to fill start time")

    def add_line_item(self, row, line_number):
        """Add a single line item (act)"""
        logging.info(f"Adding line item {line_number}: Act {row['Act_Code']} on {row['Claim_Date']}")
        
        # Make sure no popups are blocking
        time.sleep(0.5)
        try:
            WebDriverWait(self.driver, 3).until(
                EC.invisibility_of_element_located((By.CLASS_NAME, "dxpcModalBackLite_MaterialFacturation"))
            )
        except:
            pass
        
        # Click LINE NUMBER tab if we're coming from Additional Information
        activity_sector = str(row['Activity_Sector'])
        if activity_sector == '3' or activity_sector == '16' or row['Claim_Kind'] == 'teaching':
            logging.info("Switching back to Line number tab")
            clicked = False
            
            # Method 1: Click using the link ID directly with JavaScript (works even if display:none)
            try:
                self.driver.execute_script("""
                    var link = document.getElementById('EditPanelTabs_T0T');
                    if(link) {
                        link.click();
                        return true;
                    }
                    return false;
                """)
                time.sleep(1)
                logging.info("✓ Clicked Line number tab (method 1 - JavaScript by ID)")
                clicked = True
            except Exception as e:
                logging.warning(f"Method 1 failed: {e}")
            
            # Method 2: Try clicking the <a> element with EditPanelTabs_AT0T
            if not clicked:
                try:
                    self.driver.execute_script("""
                        var link = document.getElementById('EditPanelTabs_AT0T');
                        if(link) {
                            link.click();
                            return true;
                        }
                        return false;
                    """)
                    time.sleep(1)
                    logging.info("✓ Clicked Line number tab (method 2 - active tab link)")
                    clicked = True
                except Exception as e:
                    logging.warning(f"Method 2 failed: {e}")
            
            # Method 3: Find any link with "Line number" text and force click
            if not clicked:
                try:
                    self.driver.execute_script("""
                        var links = document.getElementsByTagName('a');
                        for(var i = 0; i < links.length; i++) {
                            var span = links[i].querySelector('span.dx-vam');
                            if(span && span.textContent.trim() === 'Line number') {
                                links[i].click();
                                return true;
                            }
                        }
                        return false;
                    """)
                    time.sleep(1)
                    logging.info("✓ Clicked Line number tab (method 3 - search by text)")
                    clicked = True
                except Exception as e:
                    logging.warning(f"Method 3 failed: {e}")
            
            if not clicked:
                logging.error("Failed to click Line number tab - start time field may not be accessible!")
        
        # Wait for tab content to load and fields to become accessible
        logging.info("Waiting for Line number tab content to load...")
        time.sleep(1.5)
        
        # Verify start time field is present and visible
        try:
            start_time_visible = self.driver.execute_script("""
                var field = document.getElementById('txtStartTime_I');
                if(field) {
                    var rect = field.getBoundingClientRect();
                    return rect.width > 0 && rect.height > 0;
                }
                return false;
            """)
            if start_time_visible:
                logging.info("✓ Start time field is visible and ready")
            else:
                logging.warning("Start time field exists but may not be visible yet")
                time.sleep(1)
        except Exception as e:
            logging.warning(f"Could not verify start time field visibility: {e}")
        
        # Fill Start Time (teaching has none, so the field is left alone)
        if row['Claim_Kind'] == 'teaching' and pd.isna(row['Start_Time']):
            logging.info("Teaching - no start time to fill")
        else:
            self.fill_start_time(row)
        
        # Fill Act Code (DevExpress control)
        try:
            act_code_str = str(row['Act_Code']).strip()
            logging.info(f"Attempting to fill act code: {act_code_str}")
            
            filled = False
            
            # Method 1: Direct interaction with AjoutRapide field
            try:
                act_code_field = self.driver.find_element(By.ID, "AjoutRapide")
                
                # Use JavaScript to set value and trigger events
                self.driver.execute_script("""
                    var field = arguments[0];
                    var value = arguments[1];
                    field.value = value;
                    field.dispatchEvent(new Event('input', { bubbles: true }));
                    field.dispatchEvent(new Event('change', { bubbles: true }));
                    field.dispatchEvent(new Event('blur', { bubbles: true }));
                """, act_code_field, act_code_str)
                time.sleep(0.5)
                
                # Verify
                entered_value = act_code_field.get_attribute('value')
                if entered_value == act_code_str:
                    logging.info(f"✓ Method 1: Filled act code via JavaScript: {act_code_str}")
                    filled = True
                else:
                    logging.warning(f"Method 1 failed: expected {act_code_str}, got {entered_value}")
            except Exception as e:
                logging.warning(f"Method 1 (AjoutRapide) failed: {e}")
            
            # Method 2: Try clicking, clearing, and typing
            if not filled:
                try:
                    act_code_field = self.driver.find_element(By.ID, "AjoutRapide")
                    
                    # Focus using JavaScript
                    self.driver.execute_script("arguments[0].focus();", act_code_field)
                    time.sleep(0.3)
                    
                    # Clear and type
                    act_code_field.clear()
                    act_code_field.send_keys(act_code_str)
                    time.sleep(0.3)
                    
                    # Press Tab to confirm
                    act_code_field.send_keys(Keys.TAB)
                    time.sleep(0.3)
                    
                    logging.info(f"✓ Method 2: Filled act code by typing: {act_code_str}")
                    filled = True
                except Exception as e:
                    logging.warning(f"Method 2 (type and tab) failed: {e}")
            
            # Method 3: Find any field with "Rapide" or act-related ID
            if not filled:
                try:
                    act_code_field = self.driver.find_element(By.XPATH,
                        "//input[contains(@id, 'Rapide') or contains(@id, 'ActCode') or contains(@id, 'actcode')]")
                    
                    self.driver.execute_script("""
                        var field = arguments[0];
                        var value = arguments[1];
                        field.value = value;
                        field.dispatchEvent(new Event('change', { bubbles: true }));
                    """, act_code_field, act_code_str)
                    time.sleep(0.3)
                    logging.info(f"✓ Method 3: Filled act code: {act_code_str}")
                    filled = True
                except Exception as e:
                    logging.warning(f"Method 3 (XPath search) failed: {e}")
            
            if not filled:
                logging.error("All methods to fill act code failed!")
                self.driver.save_screenshot("act_code_failed.png")
                raise Exception("Could not fill act code field with any method")
                
            logging.info("Act code filled, moving to Add button section...")
            
        except Exception as e:
            logging.error(f"Failed to fill act code: {e}")
            raise Exception("Failed to fill act code")
        
        # Click Add button
        if not self.wait_and_click(By.ID, "btnNewAct"):
            raise Exception("Failed to click Add button")
        
        time.sleep(1)
        
        # Check for Act Code validation errors (specific error message)
        try:
            error_elem = self.driver.find_element(
                By.XPATH, 
                "//b[contains(text(), 'act code') and contains(text(), 'not valid')] | //b[contains(text(), 'code d') and contains(text(), 'pas valide')]"
            )
            if error_elem.is_displayed():
                error_text = error_elem.text.strip()
                logging.error(f"❌ ACT CODE ERROR: {error_text}")
                logging.error(f"Invalid Act Code: {row['Act_Code']} for Activity Sector: {row['Activity_Sector']}")
                raise Exception(f"Invalid Act Code: {row['Act_Code']} - {error_text}")
        except NoSuchElementException:
            # No error - Act Code is valid
            pass
        
        # Check for general validation errors (Make corrections or ignore)
        try:
            validation_header = self.driver.find_element(
                By.XPATH,
                "//b[contains(text(), 'Make corrections') or contains(text(), 'Apportez des corrections')]"
            )
            if validation_header.is_displayed():
                logging.error("❌ VALIDATION ERRORS DETECTED:")
                
                # Get all validation error messages
                validation_errors = self.driver.find_elements(
                    By.XPATH,
                    "//span[@class='validationMessage']"
                )
                
                error_messages = []
                for error_elem in validation_errors:
                    if error_elem.is_displayed():
                        error_text = error_elem.text.strip()
                        if error_text and error_text != "Error(s) found:" and error_text != "Erreur(s) trouvée(s):":
                            error_messages.append(error_text)
                            logging.error(f"  • {error_text}")
                
                if error_messages:
                    combined_errors = " | ".join(error_messages)
                    logging.error(f"Act Code {row['Act_Code']} - Validation errors found")
                    raise Exception(f"Validation errors for Act {row['Act_Code']}: {combined_errors}")
        except NoSuchElementException:
            # No validation errors
            pass
        
        # Click on the line number to open popup - with backdrop removal to prevent click intercept
        try:
            # CRITICAL: Remove all overlays/backdrops that might intercept clicks
            self.driver.execute_script("""
                // Remove main backdrop
                var backdrop = document.getElementById('divBackdrop');
                if(backdrop) {
                    backdrop.remove();
                }
                
                // Remove any other modal backdrops
                var overlays = document.querySelectorAll('.modal-backdrop, [class*="backdrop"], [id*="backdrop"]');
                for(var i = 0; i < overlays.length; i++) {
                    overlays[i].remove();
                }
                
                // Make sure body is not intercepting
                document.body.style.pointerEvents = 'auto';
            """)
            time.sleep(0.3)
            
            # Find line number elements
            line_elements = self.driver.find_elements(By.XPATH, "//span[contains(text(), 'Line number')]")
            if line_elements:
                line_element = line_elements[-1]
                
                # Scroll into view first
                self.driver.execute_script("""
                    arguments[0].scrollIntoView({behavior: 'instant', block: 'center'});
                """, line_element)
                time.sleep(0.2)
                
                # Use JavaScript click to avoid intercept issues
                self.driver.execute_script("arguments[0].click();", line_element)
                time.sleep(1)
                logging.info("✓ Clicked line number via JavaScript")
            else:
                raise Exception("Line number element not found")
        except Exception as e:
            logging.warning(f"Failed to click line number: {e}")
            raise
        
        # Fill Claim Date in popup
        # Wait for popup to be fully loaded
        time.sleep(0.5)
        
        # Remove backdrop right before filling (in case it regenerated)
        self.driver.execute_script("""
            var backdrop = document.getElementById('divBackdrop');
            if(backdrop) {
                backdrop.style.display = 'none';
                backdrop.style.visibility = 'hidden';
                backdrop.style.zIndex = '-1';
            }
        """)
        
        date_field_id = f"detailDatePicker{line_number}"
        try:
            # Try to find and fill the date field
            date_field = WebDriverWait(self.driver, 5).until(
                EC.presence_of_element_located((By.ID, date_field_id))
            )
            # Use JavaScript to click and focus (bypasses any overlays)
            self.driver.execute_script("""
                arguments[0].scrollIntoView(true); 
                arguments[0].focus(); 
                arguments[0].click();
            """, date_field)
            time.sleep(0.5)
            
            date_field.clear()
            date_field.send_keys(str(row['Claim_Date']))
            time.sleep(0.3)
            entered = date_field.get_attribute('value')
            if entered != str(row['Claim_Date']):
                raise Exception(f"Claim date field shows '{entered}', expected '{row['Claim_Date']}'")
            logging.info(f"Filled claim date: {row['Claim_Date']}")
        except TimeoutException:
            logging.warning(f"Failed to fill claim date with ID {date_field_id}, trying alternative")
            try:
                date_field = WebDriverWait(self.driver, 3).until(
                    EC.presence_of_element_located((By.NAME, f"Details[{line_number-1}].ServiceDate"))
                )
                self.driver.execute_script("arguments[0].focus(); arguments[0].click();", date_field)
                time.sleep(0.3)
                date_field.clear()
                date_field.send_keys(str(row['Claim_Date']))
                time.sleep(0.3)
            except:
                raise Exception("Failed to fill claim date")
            entered = date_field.get_attribute('value')
            if entered != str(row['Claim_Date']):
                raise Exception(f"Claim date field shows '{entered}', expected '{row['Claim_Date']}'")
            logging.info(f"Filled claim date using alternative selector")
        
        # Click referring professional icon OR fill licence field directly
        ref_prof_btn_id = f"btnSelectReferringDoctor_{line_number}"
        
        # Check if this act code requires a referring professional
        act_code_base = str(row['Act_Code']).split('#')[0].strip()  # Get base code without # suffix
        requires_ref_prof = act_code_base in ['9160', '9108', '9170']
        
        if requires_ref_prof:
            logging.info(f"Act code {act_code_base} requires referring professional")
            
            # Remove backdrop again right before filling referring professional
            self.driver.execute_script("""
                var backdrop = document.getElementById('divBackdrop');
                if(backdrop) {
                    backdrop.style.display = 'none';
                    backdrop.style.visibility = 'hidden';
                    backdrop.style.zIndex = '-1';
                }
            """)
            time.sleep(0.3)
            
            try:
                # First try to find the licence number field directly (faster method)
                licence_field_id = f"ReferringDoctorLicence_{line_number}"
                licence_field = WebDriverWait(self.driver, 5).until(
                    EC.presence_of_element_located((By.ID, licence_field_id))
                )
                
                # Use JavaScript to bypass any overlays and focus/click the field
                self.driver.execute_script("""
                    var field = arguments[0];
                    field.scrollIntoView(true);
                    field.focus();
                    field.click();
                """, licence_field)
                time.sleep(0.8)
                
                # Clear and fill using JavaScript to ensure it works
                self.driver.execute_script("arguments[0].value = '';", licence_field)
                time.sleep(0.2)
                
                licence_field.send_keys(str(row['Referring_Professional_ID']))
                time.sleep(0.3)
                logging.info(f"Filled referring professional ID: {row['Referring_Professional_ID']}")
                
            except (NoSuchElementException, TimeoutException):
                # Fallback: use the search popup method
                logging.info("Using referring professional search popup...")
                if not self.wait_and_click(By.ID, ref_prof_btn_id):
                    logging.warning(f"Failed to click referring prof button with ID {ref_prof_btn_id}")
                    if not self.wait_and_click(By.CLASS_NAME, "btnSelectReferringDoctor"):
                        raise Exception("Failed to click referring professional button")
                
                time.sleep(1)
                
                # Click Select in referring professional popup
                try:
                    select_link = self.driver.find_element(
                        By.XPATH, 
                        f"//a[contains(@href, 'SelectReferringDoctor') and contains(@href, '{row['Referring_Professional_ID']}')]"
                    )
                    select_link.click()
                    time.sleep(0.5)
                except NoSuchElementException:
                    logging.warning("Specific referring prof not found, clicking any Select button")
                    select_links = self.driver.find_elements(By.XPATH, "//a[text()='Select']")
                    if select_links:
                        select_links[0].click()
                        time.sleep(0.5)
                    else:
                        raise Exception("Failed to click Select in referring prof popup")
        else:
            # Act code does NOT require referring professional - clear the field if it has a value
            logging.info(f"Act code {act_code_base} does NOT require referring professional - clearing field")
            try:
                licence_field_id = f"ReferringDoctorLicence_{line_number}"
                licence_field = self.driver.find_element(By.ID, licence_field_id)
                
                # Clear the field using JavaScript
                self.driver.execute_script("arguments[0].value = '';", licence_field)
                logging.info("Cleared referring professional field")
            except NoSuchElementException:
                logging.info("Referring professional field not found - skipping clear")
        
        # Click OK in the act details popup
        ok_btn_id = f"btnOK_{line_number}"
        if not self.wait_and_click(By.ID, ok_btn_id):
            logging.warning(f"Failed to click OK with ID {ok_btn_id}, trying class")
            if not self.wait_and_click(By.CLASS_NAME, "btnOK"):
                raise Exception("Failed to click OK button")
        
        time.sleep(0.5)
        logging.info(f"Line item {line_number} added successfully")

    def save_and_start_new(self, hin, activity_sector):
        """Click Save + New Bill button and wait for new form"""
        logging.info("Saving claim and opening new form...")
        
        # Scroll to the save button to ensure it's visible
        try:
            save_button = self.driver.find_element(By.ID, "btnSaveAndNew")
            self.driver.execute_script("arguments[0].scrollIntoView(true);", save_button)
            time.sleep(0.5)
        except NoSuchElementException:
            logging.error("Save + New Bill button not found!")
            raise Exception("Failed to find Save + New Bill button")
        
        # Click Save + New Bill button using JavaScript to bypass any overlays
        try:
            self.driver.execute_script("document.getElementById('btnSaveAndNew').click();")
            logging.info("Clicked Save + New Bill button")
        except Exception as e:
            logging.error(f"Failed to click Save + New Bill button via JavaScript: {e}")
            # Fallback: try normal click
            if not self.wait_and_click(By.ID, "btnSaveAndNew"):
                raise Exception("Failed to click Save + New Bill button")
        
        # Wait a moment for the save to process
        time.sleep(3)
        
        # Check for error messages on the page
        error_found = False
        error_messages = []
        
        try:
            # Look for common error indicators
            error_elements = self.driver.find_elements(By.XPATH, 
                "//*[contains(@class, 'error') or contains(@class, 'alert-danger') or contains(@class, 'validation')]")
            
            for elem in error_elements:
                if elem.is_displayed() and elem.text.strip():
                    error_messages.append(elem.text.strip())
                    error_found = True
            
            # Also check for specific error text
            if "error" in self.driver.page_source.lower() or "erreur" in self.driver.page_source.lower():
                # Look for error text on page
                body_text = self.driver.find_element(By.TAG_NAME, "body").text
                if "error" in body_text.lower() or "erreur" in body_text.lower():
                    # Try to find the specific error message
                    for line in body_text.split('\n'):
                        if 'error' in line.lower() or 'erreur' in line.lower():
                            if line.strip() and line.strip() not in error_messages:
                                error_messages.append(line.strip())
                                error_found = True
        except Exception as e:
            logging.warning(f"Error while checking for error messages: {e}")
        
        # Log errors if found
        if error_found and error_messages:
            error_text = " | ".join(error_messages[:5])  # Limit to first 5 errors
            logging.error(f"⚠️ SAVE ERROR for {hin}, Activity Sector {activity_sector}: {error_text}")
            logging.error(f"Claim may not have been saved successfully!")
            # Still continue to next claim
        else:
            # Check for Transaction History or new form (success indicator)
            try:
                # Wait for either Transaction History or the HIN field to be ready (indicates new form)
                WebDriverWait(self.driver, 10).until(
                    lambda d: d.find_elements(By.XPATH, "//*[contains(text(), 'Transaction')]") or 
                              d.find_elements(By.ID, "txtHIN")
                )
                logging.info("✓ Claim saved successfully - new form ready")
            except TimeoutException:
                logging.warning("⚠️ Couldn't confirm save success - continuing anyway")
        
        # Wait for the new form to be fully loaded
        time.sleep(2)
        
        # Verify we're on a fresh form by checking if HIN field is empty
        try:
            hin_field = self.driver.find_element(By.ID, "txtHIN")
            if hin_field.get_attribute('value'):
                logging.warning("HIN field not empty - form may not be fresh")
        except:
            pass
        
        logging.info("New claim form ready")
        
        return not error_found  # Return True if no errors, False if errors found

    def navigate_to_fresh_form(self):
        """Navigate to a fresh billing form by clicking plus icon and Create Act Claim"""
        try:
            logging.info("Attempting to navigate to fresh claim form...")
            
            # Method 1: Click the plus icon, then "Create Act Claim" link
            try:
                # Find and click the plus icon
                plus_icon = self.driver.find_element(By.CSS_SELECTOR, "span.icon.icon--plus")
                plus_icon.click()
                time.sleep(1)
                logging.info("✓ Clicked plus icon")
                
                # Find and click "Create Act Claim" link
                create_link = self.driver.find_element(By.XPATH, "//a[@href='/FacturationWeb/Claim/Billing/Act/Edit?ori=2']")
                create_link.click()
                time.sleep(2)
                logging.info("✓ Clicked 'Create Act Claim' - new form should be loading")
                
                # Wait for the new form to load
                WebDriverWait(self.driver, 10).until(
                    EC.presence_of_element_located((By.ID, "txtHIN"))
                )
                time.sleep(1)
                logging.info("✓ New claim form loaded successfully")
                return True
                
            except Exception as e:
                logging.warning(f"Method 1 (plus icon) failed: {e}")
            
            # Method 2: Navigate directly to the URL
            try:
                self.driver.get("https://solutions.facturation.net/FacturationWeb/Claim/Billing/Act/Edit?ori=2")
                time.sleep(3)
                logging.info("✓ Navigated directly to Create Act Claim URL")
                
                # Wait for form to load
                WebDriverWait(self.driver, 10).until(
                    EC.presence_of_element_located((By.ID, "txtHIN"))
                )
                logging.info("✓ New claim form loaded successfully")
                return True
                
            except Exception as e:
                logging.warning(f"Method 2 (direct URL) failed: {e}")
            
            # Method 3: Try clicking "Save + New Bill" if we're on a form
            # (never for an on-call or teaching claim: it could save one you skipped)
            if getattr(self, 'current_kind', 'patient') == 'patient':
                try:
                    save_new_btn = self.driver.find_element(By.ID, "btnSaveAndNew")
                    if save_new_btn.is_displayed():
                        save_new_btn.click()
                        time.sleep(3)
                        logging.info("✓ Clicked 'Save + New Bill' button")
                        return True
                except Exception as e:
                    logging.warning(f"Method 3 (Save + New Bill) failed: {e}")
            
            logging.error("All methods to navigate to fresh form failed")
            return False
            
        except Exception as e:
            logging.error(f"Error navigating to fresh form: {e}")
            return False

    def process_claim(self, hin, activity_sector, claim_data):
        """Process all line items for one claim (HIN + Activity Sector combination)"""
        kind = claim_data.iloc[0]['Claim_Kind']
        self.current_kind = kind
        name = f"HIN {hin}" if kind == 'patient' else hin
        try:
            logging.info(f"\n{'='*60}")
            logging.info(f"Processing claim:")
            logging.info(f"  {name}")
            logging.info(f"  Activity Sector: {activity_sector}")
            logging.info(f"  Total line items: {len(claim_data)}")
            logging.info(f"{'='*60}")
            
            # CRITICAL: Verify form is clean before starting
            try:
                hin_field = self.driver.find_element(By.ID, "txtHIN")
                current_hin = hin_field.get_attribute('value')
                if current_hin and current_hin.strip():
                    logging.warning(f"HIN field not empty (contains: {current_hin}) - form may not be fresh")
                    logging.info("Attempting to navigate to fresh form...")
                    if self.navigate_to_fresh_form():
                        logging.info("✓ Navigated to fresh form")
                    else:
                        logging.warning("Could not auto-navigate to fresh form - clearing HIN manually")
                        hin_field.clear()
                        time.sleep(0.5)
            except Exception as e:
                logging.warning(f"Could not verify form state: {e}")
            
            if kind == 'patient':
                self.fill_patient_info(claim_data)
            else:
                self.fill_special_info(claim_data)
            
            for idx, (_, row) in enumerate(claim_data.iterrows(), start=1):
                self.add_line_item(row, idx)
            
            if kind != 'patient':
                self.confirm_before_saving(f"{name}, sector {activity_sector}")
            
            # Save returns True if successful, False if errors detected
            save_successful = self.save_and_start_new(hin, activity_sector)
            
            # With no HIN, an unsaved on-call/teaching form looks like a fresh one. If its act is
            # still there, it wasn't saved: open a clean form so the next claim doesn't land on top.
            if kind != 'patient':
                if save_successful and self.driver.find_elements(By.ID, "detailDatePicker1"):
                    logging.error("The act is still on the form after saving - this claim was probably NOT saved")
                    save_successful = False
                if not save_successful and not self.navigate_to_fresh_form():
                    input("Open a fresh billing form (plus icon, Create Act Claim), then press Enter to continue...")
            
            if save_successful:
                logging.info(f"✓ Claim completed successfully ({name}, Sector: {activity_sector})")
            else:
                logging.warning(f"⚠️ Claim completed with errors ({name}, Sector: {activity_sector}) - check details above")
            
            return save_successful
            
        except Exception as e:
            logging.error(f"✗ Error processing claim ({name}, Sector: {activity_sector}): {e}")
            logging.error("Attempting to recover and continue to next claim...")

            # Close any website alert popup first, or nothing else can be clicked
            self.dismiss_alert()

            # Try to get back to a clean state
            try:
                # First, try to close any open popups with ESC
                body = self.driver.find_element(By.TAG_NAME, "body")
                body.send_keys(Keys.ESCAPE)
                time.sleep(1)
                body.send_keys(Keys.ESCAPE)
                time.sleep(1)
                
                # Check if we can see the Save + New Bill button (means we're still on the form)
                try:
                    save_btn = self.driver.find_element(By.ID, "btnSaveAndNew")
                    if save_btn.is_displayed():
                        logging.info("Still on billing form - attempting to navigate to fresh form")
                        
                        # Use the proper navigation function
                        if self.navigate_to_fresh_form():
                            logging.info("✓ Successfully navigated to fresh form")
                            return False
                        else:
                            logging.warning("Failed to navigate to fresh form automatically")
                except:
                    pass
                
                # Try the navigate function anyway
                if self.navigate_to_fresh_form():
                    logging.info("✓ Recovered - navigated to fresh form")
                    return False
                
                # If nothing worked, ask for manual intervention
                logging.warning("Automatic recovery failed")
                logging.error("Manual intervention needed - please navigate to a fresh billing form")
                logging.error("Click the plus icon, then 'Create Act Claim'")
                input("Press Enter when you're on a fresh billing form to continue with next claim...")
                return False
                
            except Exception as recovery_error:
                logging.error(f"Recovery failed: {recovery_error}")
                logging.error("Manual intervention needed - navigate to a fresh billing form")
                input("Press Enter when you're on a fresh billing form to continue with next claim...")
                return False

    def run(self):
        """Main execution method"""
        try:
            logging.info("Starting Facturation.net automation")
            logging.info(f"CSV file: {self.csv_file}")
            
            self.setup_driver()
            claims = self.read_csv()
            
            success_count = 0
            error_count = 0
            failed_claims = []

            # UPDATED: Unpack both HIN and Activity_Sector from groupby
            for (hin, activity_sector), claim_data in claims:
                if self.process_claim(hin, activity_sector, claim_data):
                    success_count += 1
                else:
                    error_count += 1
                    dates = ", ".join(sorted(set(str(d) for d in claim_data['Claim_Date'])))
                    if claim_data.iloc[0]['Claim_Kind'] == 'patient':
                        failed_claims.append(f"HIN {hin}, sector {activity_sector}, dates {dates}")
                    else:
                        codes = ", ".join(claim_data['Act_Code'])
                        failed_claims.append(f"{hin}, sector {activity_sector}, code {codes}")

                time.sleep(1)

            logging.info(f"\n{'='*60}")
            logging.info("AUTOMATION COMPLETE")
            logging.info(f"Successfully processed: {success_count} claims")
            logging.info(f"Errors: {error_count} claims")
            if failed_claims:
                logging.info("Claims that need checking (keep only these rows if you rerun):")
                for claim in failed_claims:
                    logging.info(f"  - {claim}")
            logging.info(f"Log saved to: {os.path.abspath(LOG_FILE)}")
            logging.info(f"{'='*60}")
            
        except Exception as e:
            logging.error(f"Fatal error: {e}")
            raise
        finally:
            if self.driver:
                logging.info("Keeping browser open for review")

def main():
    """Entry point"""
    csv_file = "billing_data.csv"
    
    print("\n" + "="*60)
    print("FACTURATION.NET AUTOMATION - WINDOWS")
    print("Patients, on-call stipends and trainee teaching")
    print("="*60)
    print("\nBefore running, make sure:")
    print("1. Chrome is open")
    print("2. You are logged into Facturation.net")
    print("3. You are on the billing form page")
    print("4. Your CSV file 'billing_data.csv' is in this folder")
    print("\nNOTE: This version creates a NEW claim when:")
    print("  - HIN changes")
    print("  - Activity Sector changes (even for same HIN)")
    print("  - The day or trainee changes (on call and teaching)")
    if CHECK_BEFORE_SAVING:
        print("\nOn-call and teaching claims wait for you to check them before saving.")
    print("\nPress Enter to continue or Ctrl+C to cancel...")
    input()
    
    automation = FacturationAutomation(csv_file)
    automation.run()

if __name__ == "__main__":
    main()
