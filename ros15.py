"""CFSS Southern on-call roster. Run: streamlit run ros14.py"""
import calendar
import hashlib
import hmac
import os
import tempfile
from datetime import date, timedelta
from html import escape
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title='CFSS Southern Roster', layout='wide')
st.markdown('''<style>
.stApp {background-color:#F3F8F6}
h1,h2,h3 {color:#102A43!important}
[data-testid="stSidebar"] {background-color:#102A43}
[data-testid="stSidebar"] label,[data-testid="stSidebar"] h1,[data-testid="stSidebar"] h2,[data-testid="stSidebar"] h3,[data-testid="stSidebar"] p {color:#EAF7F1!important}
.stButton button[kind="primary"],[data-testid="stDownloadButton"] button {background-color:#16835D!important;color:white!important;border-color:#16835D!important}
[data-testid="stSidebar"] [data-testid="stExpander"] details > summary {background-color:#F28C28!important;border-radius:8px;padding:10px!important;color:#102A43!important;font-weight:700}
[data-testid="stSidebar"] [data-testid="stExpander"] details > summary p {color:#102A43!important;font-weight:700}
</style>''', unsafe_allow_html=True)
# Authentication settings: configure in .streamlit/secrets.toml or Streamlit Cloud secrets.
# [auth]
# username = "your_username"
# password_hash = "<sha256 hex digest of your password>"
# Generate a digest with: python -c "import hashlib,getpass; print(hashlib.sha256(getpass.getpass().encode()).hexdigest())"
def login_required():
    if st.session_state.get("authenticated", False):
        with st.sidebar:
            st.caption(
                f"Signed in as {st.session_state.get('login_user', 'User')}"
            )

            if st.button(
                "🚪 Log out",
                type="primary",
                use_container_width=True,
                key="logout_button"
            ):
                st.session_state["authenticated"] = False
                st.session_state.pop("login_user", None)
                st.rerun()
        return

    st.title('CFSS Southern | Login')
    st.write('Developed by CFSS Tech-Experts @2027')
    # Local login credentials; no secrets.toml required.
    expected_user = 'admin'
    expected_hash = hashlib.sha256(b'admin').hexdigest()
    with st.form('login_form'):
        username = st.text_input('Username', autocomplete='username')
        password = st.text_input('Password', type='password', autocomplete='current-password')
        submitted = st.form_submit_button('Log in', type='primary', use_container_width=True)
    if submitted:
        password_hash = hashlib.sha256(password.encode('utf-8')).hexdigest()
        user_ok = hmac.compare_digest(username.encode('utf-8'), expected_user.encode('utf-8'))
        pass_ok = hmac.compare_digest(password_hash, expected_hash)
        if user_ok and pass_ok:
            st.session_state['authenticated'] = True
            st.session_state['login_user'] = username
            st.rerun()
        else:
            st.error('Incorrect username or password.')
    st.stop()

login_required()
st.title('CFSS Southern | Monthly On-Call Roster')

COLUMNS = ['GAL','MAT','RAT','KLT','HAM','AMP','BAD']
DEFAULTS = {
    'A': ['#','SOU_MAT_E212','SOU_AWI_E221','WES_KLT_E071','SOU_HAM_E207','SOU_AMP_E201','SOU_BAD_E223'],
    'B': ['SOU_GAL_E203','SOU_MAT_E213','SOU_EMB_E217','SOU_KLT_E210','SOU_HAM_E208','SOU_AMP_E202','SOU_BAD_E224'],
    'C': ['','','','SOU_KLT_E227','','',''],
}

# Each group is an editable list of (area, team member/code). Adding a member
# to an existing area places both names in that roster cell, separated by commas.
for group in ('A','B','C'):
    key = f'group_{group}_rows'
    if key not in st.session_state:
        st.session_state[key] = [
            {'area': area, 'member': member}
            for area, member in zip(COLUMNS, DEFAULTS[group]) if member
        ]

for group in ('A', 'B', 'C'):
    st.session_state.setdefault(f'group_{group}_added', [])

def edit_group(group):
    key = f'group_{group}_rows'
    with st.expander(f'Group {group}', expanded=False):
        st.caption('Enter an Area and Team Code, then select Add or Remove. Existing entries remain hidden.')
        with st.form(key=f'edit_group_{group}', clear_on_submit=True):
            area = st.text_input('Area', value='', placeholder='Enter area (e.g. GAL or AMB)')
            member = st.text_input('Team Code', value='', placeholder='Enter team code')
            add_col, remove_col = st.columns(2)
            with add_col:
                add_clicked = st.form_submit_button('+ ➕', use_container_width=True)
            with remove_col:
                remove_clicked = st.form_submit_button('- ➖', use_container_width=True)
            if add_clicked or remove_clicked:
                area = area.strip().upper()
                member = member.strip()
                if not area or not member:
                    st.warning('Enter both Area and Team Code.')
                elif add_clicked:
                    if any(row['area'].strip().upper() == area and row['member'].strip().casefold() == member.casefold() for row in st.session_state[key]):
                        st.warning('This Area / Team Code already exists in this group.')
                    else:
                        entry = {'area': area, 'member': member}
                        st.session_state[key].append(entry)
                        st.success(f'Added {area} / {member} to Group {group}.')
                else:
                    match = next((i for i, row in enumerate(st.session_state[key]) if row['area'].strip().upper() == area and row['member'].strip().casefold() == member.casefold()), None)
                    if match is None:
                        st.warning('No matching Area / Team Code found in this group.')
                    else:
                        entry = st.session_state[key].pop(match)
                        added = st.session_state[f'group_{group}_added']
                        if entry in added:
                            added.remove(entry)
                        st.success(f'Removed {area} / {member} from Group {group}.')

def group_map(group):
    mapping = {}
    for row in st.session_state[f'group_{group}_rows']:
        name = row['member'].strip()
        area = row['area'].strip().upper()
        if name and area:
            mapping.setdefault(area, []).append(name)
    return {area: ', '.join(names) for area, names in mapping.items()}

def generate(year, month, anchor, block_days, groups, areas):
    first = date(year, month, 1)
    rows = []
    for i in range(calendar.monthrange(year, month)[1]):
        current = first + timedelta(days=i)
        block = (current - anchor).days // block_days
        standard = groups['B'] if block % 2 == 0 else groups['A']
        values = {area: standard.get(area, '') for area in areas}
        # Preserve the original KLT B -> A -> C rotation.
        if 'KLT' in areas:
            values['KLT'] = groups[('B', 'A', 'C')[block % 3]].get('KLT', '')
        rows.append({'Date': current, **values})
    return pd.DataFrame(rows)

def export_excel(data, year, month):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl', datetime_format='DD-MMM') as writer:
        export = data.copy()
        export['Date'] = pd.to_datetime(export['Date'])
        export.to_excel(writer, sheet_name='Roster', index=False, startrow=2)
        ws = writer.sheets['Roster']
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(data.columns))
        title = ws['A1']
        title.value = f'CFSS Southern Duty Roster | {calendar.month_name[month]} {year}'
        title.font = Font(bold=True, color='FFFFFF', size=15)
        title.fill = PatternFill('solid', fgColor='102A43')
        title.alignment = Alignment(horizontal='center')
        ws.row_dimensions[1].height = 29
        for cell in ws[3]:
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='16835D')
            cell.alignment = Alignment(horizontal='center')
        for r in range(4, ws.max_row+1):
            day = data.iloc[r-4]['Date'].weekday()
            if day in (5, 6):
                color = 'FFC0CB' if day == 5 else 'D1F5D3'
                for cell in ws[r]:
                    cell.fill = PatternFill('solid', fgColor=color)
            ws.cell(r, 1).number_format = 'DD-MMM'
        for i, width in enumerate([15]+[25]*(len(data.columns)-1), 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = 'B4'
        ws.auto_filter.ref = f'A3:{get_column_letter(len(data.columns))}{ws.max_row}'
        ws.sheet_view.showGridLines = False
    return buffer.getvalue()

with st.sidebar:
    st.header('Roster Settings')
    now = date.today()
    year = int(st.number_input('Year', min_value=2020, max_value=2100, value=now.year))
    month = st.selectbox('Month', range(1,13), index=now.month-1, format_func=lambda x: calendar.month_name[x])
    anchor = st.date_input('Shift Begin', value=date(2026,12,6))
    block_days = int(st.number_input('Shift Days', min_value=1, max_value=31, value=7))
    for group in ('A','B','C'):
        edit_group(group)

groups = {group: group_map(group) for group in ('A','B','C')}
areas = list(dict.fromkeys(COLUMNS + [area for g in groups.values() for area in g]))
roster = generate(year, month, anchor, block_days, groups, areas)
st.subheader('Shift')
col1, col2 = st.columns(2)
with col1:
    st.markdown('**Weekdays (Monday - Friday)**')
    st.info('05:00 PM - 08:30 AM (Next Day)')
with col2:
    st.markdown('**Weekends & Public Holidays**')
    st.info('06:00 PM - 08:30 AM (Next Day)')
st.divider()
st.subheader(f'{calendar.month_name[month]} {year}')
display = roster.copy()
weekdays = display['Date'].map(lambda d: d.weekday())
display['Date'] = display['Date'].map(lambda d: d.strftime('%d-%b'))
def highlight(row):
    day = weekdays.loc[row.name]
    style = 'background-color:#FFC0CB;color:#602A43' if day == 5 else ('background-color:#D1F5D3;color:#102A43' if day == 6 else '')
    return [style]*len(row)
st.dataframe(display.style.apply(highlight, axis=1), use_container_width=True, hide_index=True)

on_call_contacts = pd.DataFrame([
    ('MAT E212','Prabath','777336359'),('MAT E213','Ajantha','773336213'),
    ('GAL E203','Saminda','777334282'),('KLT E204','Nadun','777331101'),
    ('KLT E210','Sathsara','777334368'),('KLT E227','Sithmaka','763975854'),
    ('HAM E207','Nawod','763870653'),('HAM E208','Kumara','777336035'),
    ('AMP E201','Anushanka','777330910'),('AMP E202','Ranga','777336112'),
    ('BAD E223','Shalika','777336112'),('BAD E224','Nishan','777338213')
], columns=['Shift','Leader','Contact'])
weekly_escalation = pd.DataFrame([
    ('1st','Dimuth','773336220'),('2nd','Darshana','773336231'),
    ('3rd','Lasantha','777338097'),('4th','Udesh','777336381')
], columns=['Week','Leader','Contact'])

st.divider()
left, right = st.columns(2, gap='large')
with left:
    st.subheader('Team Contact')
    st.dataframe(on_call_contacts, use_container_width=True, hide_index=True, height=460)
with right:
    st.subheader('RBO Contact')
    st.dataframe(weekly_escalation, use_container_width=True, hide_index=True, height=460)

def send_via_outlook(data, year, month, contacts, escalation):
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError('Install pywin32: python -m pip install pywin32. Windows classic Outlook is required.') from exc
    def html_table(df, is_roster=False):
        head = ''.join(f'<th style="background:#102A43;color:white;border:1px solid #CBD5E1;padding:5px 7px;text-align:left">{escape(str(c))}</th>' for c in df.columns)
        rows = []
        for index, row in df.iterrows():
            bg = '#FFFFFF' if index % 2 == 0 else '#F1F6FA'
            if is_roster:
                day = row['Date'].weekday()
                if day == 5: bg = '#FFC0CB'
                if day == 6: bg = '#D1F5D3'
            cells = ''.join(f'<td style="border:1px solid #D5DFE8;padding:3px 7px;background:{bg};white-space:nowrap">{escape(value.strftime("%d-%b") if is_roster and col == "Date" else str(value))}</td>' for col, value in row.items())
            rows.append('<tr>'+cells+'</tr>')
        return '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;font-family:Arial;font-size:11px;width:100%;margin-bottom:10px"><thead><tr>'+head+'</tr></thead><tbody>'+''.join(rows)+'</tbody></table>'
    html = ('<html><body style="font-family:Arial;color:#102A43;background:#F3F8F6">'
        '<table style="width:100%;max-width:1050px;background:white"><tr><td style="padding:18px">'
        '<div style="background:#102A43;color:white;padding:20px;font-size:22px;font-weight:bold">CFSS Southern | On-Call Roster</div>'
        f'<h2 style="color:#16835D">{calendar.month_name[month]} {year}</h2>'
        '<h3>SHIFT</h3><table style="width:100%;margin-bottom:18px"><tr>'
        '<td style="padding:12px;background:#E5F4EC"><b>Weekdays (Monday - Friday)</b><br>05:00 PM - 08:30 AM (Next Day)</td>'
        '<td style="padding:12px;background:#E5F0FA"><b>Weekends &amp; Public Holidays</b><br>06:00 PM - 08:30 AM (Next Day)</td>'
        '</tr></table><h3>MONTHLY ON-CALL ROSTER</h3>'+html_table(data, True)+
        '<p style="font-size:12px"><span style="background:#FFC0CB;padding:4px 12px">Saturday</span> &nbsp; <span style="background:#D1F5D3;padding:4px 12px">Sunday</span></p>'
        '<table style="width:100%;border-collapse:collapse"><tr><td valign="top" style="width:60%;padding-right:12px"><h3>TEAM CONTACT</h3>'+html_table(contacts)+'</td>'
        '<td valign="top" style="width:40%"><h3>RBO CONTACT</h3>'+html_table(escalation)+'</td></tr></table>'
        '<p style="font-size:12px">Excel roster is attached.</p></td></tr></table></body></html>')
    html += """
    <br><br>
<p style="font-family:Arial; font-size:12px; color:#102A43;">
    Regards,<br>
    <b>Udesh Wewelwala</b><br>
    Technical Expert - Enterprise Field Operations - CFSS
    </p>
    """
    filename = f'CFSS_Southern_Roster_{year}_{month:02d}.xlsx'
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            temp_path = tmp.name
            tmp.write(export_excel(data, year, month))
        outlook = win32com.client.Dispatch('Outlook.Application')
        mail = outlook.CreateItem(0)
        mail.To = 'DE - Technical Assistance Center <DE_TAC@dialog.lk>; GTECH - Broadband-TAC <broadband_tac@dbs.dialog.lk>; ANO_BB_NOC <ANO_BB_NOC@dialog.lk>; Broadband - NOC <bb_view@dialog.lk>; Ajantha Samarathunga <Ajantha.Samarathunga@dbs.dialog.lk>; Chaminda Alahakoon <Chaminda.Alahakoon-OS@dbs.dialog.lk>; Prabath Udayanga <Prabath.Udayanga@dbs.dialog.lk>; Gayan Mahagamage <Gayan.Mahagamage-OS@dbs.dialog.lk>; Hemantha Darmasiri <Hemantha.Darmasiri@dbs.dialog.lk>; Ishara Wijewardana <Ishara.Wijewardana-OS@dbs.dialog.lk>; Kumara Rajapaksha <Kumara.Rajapaksha@dbs.dialog.lk>; Nishan Abekoon <Nishan.Abekoon@dbs.dialog.lk>; Prabath Manjula <Prabath.Manjula@dbs.dialog.lk>; Premil Muthukumarana <Premil.Muthukumarana@dbs.dialog.lk>; Ranga Muthukumarana <Ranga.Muthukumarana@dbs.dialog.lk>; Shalika Daminda <Shalika.Daminda@dbs.dialog.lk>; Service Desk - DE <servicedesk@dialog.lk>; Jayantha Bandara <Jayantha.Bandara@dbs.dialog.lk>; Nawod Garusinghe <Nawod.Garusinghe@dbs.dialog.lk>; Darshana Sanjeewa <Darshana.Sanjeewa@dbs.dialog.lk>; Lasantha Perera <Lasantha.Perera@dbs.dialog.lk>; Dimuth Gunawardhana <Dimuth.Gunawardhana@dbs.dialog.lk>; Udesh Wewelwala <Udesh.Wewelwala@dbs.dialog.lk>'
        mail.CC = 'Nishan Wimaladasa <nishan.wimaladasa@dbs.dialog.lk>; CFSS RBO-Regional Ops-Southern <cfssrbo_southern@dbs.dialog.lk>; udesh83@gmail.com'
        mail.Subject = f'CFSS Southern On-Call Roster - {calendar.month_name[month]} {year}'
        mail.HTMLBody = html
        mail.Attachments.Add(temp_path, 1, 1, filename)
        mail.Send()
    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)

with st.sidebar:
    st.divider()
    st.download_button('Download', export_excel(roster, year, month), file_name=f'CFSS_Southern_Roster_{year}_{month:02d}.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', type='primary', use_container_width=True)
    if st.button('Submit', type='primary', use_container_width=True):
        try:
            send_via_outlook(roster, year, month, on_call_contacts, weekly_escalation)
        except Exception as exc:
            st.error(f'Email was not sent: {exc}')
        else:
            st.success('Roster submitted to Outlook for both recipients.')
