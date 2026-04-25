from io import BytesIO
from pathlib import Path
from uuid import uuid4

from openpyxl import load_workbook

from app import DEV_MAILBOX_PATH, app


app.config['TESTING'] = True


def extract_csrf(html: str) -> str:
    marker = 'name="csrf_token" value="'
    start = html.find(marker)
    if start == -1:
        raise RuntimeError('CSRF token not found')
    start += len(marker)
    end = html.find('"', start)
    return html[start:end]


def latest_reset_code() -> str:
    content = DEV_MAILBOX_PATH.read_text(encoding='utf-8').strip().splitlines()
    last_line = content[-1]
    return last_line.rsplit('|', 1)[-1]


if DEV_MAILBOX_PATH.exists():
    DEV_MAILBOX_PATH.unlink()

client = app.test_client()
username = f"janedoe_{uuid4().hex[:8]}"
email = f"{username}@example.com"
initial_password = 'motdepasse123'
new_password = 'nouveaupass456'

# Register
response = client.get('/register')
assert response.status_code == 200
csrf = extract_csrf(response.get_data(as_text=True))
response = client.post(
    '/register',
    data={
        'csrf_token': csrf,
        'nom': 'Doe',
        'prenom': 'Jane',
        'email': email,
        'date_naissance': '1998-05-12',
        'genre': 'Autre',
        'username': username,
        'password': initial_password,
        'confirm_password': initial_password,
    },
    follow_redirects=True,
)
assert response.status_code == 200
assert 'Inscription réussie' in response.get_data(as_text=True)

# Login with email
response = client.get('/login')
csrf = extract_csrf(response.get_data(as_text=True))
response = client.post(
    '/login',
    data={
        'csrf_token': csrf,
        'username': email,
        'password': initial_password,
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Bonjour Jane' in html
assert 'Export Excel pro' in html

# Add items
csrf = extract_csrf(html)
response = client.post(
    '/add',
    data={
        'csrf_token': csrf,
        'nom': 'Stylo bleu',
        'description': 'Stylo bille',
        'quantite': '2',
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Donnée ajoutée avec succès' in html
assert 'Stylo bleu' in html
assert 'Stock faible' in html

csrf = extract_csrf(html)
response = client.post(
    '/add',
    data={
        'csrf_token': csrf,
        'nom': 'Ramette A4',
        'description': 'Papier bureautique',
        'quantite': '12',
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Ramette A4' in html
assert 'Santé du stock' in html

# Export CSV optimized for Excel
response = client.get('/export')
assert response.status_code == 200
csv_text = response.get_data(as_text=True)
assert 'sep=;' in csv_text
assert 'Stylo bleu' in csv_text
assert 'Quantité' in csv_text

# Export Excel
response = client.get('/export/excel')
assert response.status_code == 200
assert response.mimetype == 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
workbook = load_workbook(filename=BytesIO(response.data))
sheet = workbook['Inventaire']
assert sheet['A1'].value == 'IvoireSheet_Fad · Export Excel professionnel'
values = ' '.join(str(cell.value) for row in sheet.iter_rows(min_row=1, max_row=20) for cell in row if cell.value)
assert 'Stylo bleu' in values
assert 'Ramette A4' in values

# Export PDF
response = client.get('/export/pdf')
assert response.status_code == 200
assert response.mimetype == 'application/pdf'
assert response.data.startswith(b'%PDF')
assert len(response.data) > 1500

# Profile page
response = client.get('/profile')
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Données enregistrées' in html
assert email in html
assert 'Dernière connexion' in html

# Logout
csrf = extract_csrf(html)
response = client.post('/logout', data={'csrf_token': csrf}, follow_redirects=True)
assert response.status_code == 200
assert 'Déconnecté avec succès' in response.get_data(as_text=True)

# Forgot password
response = client.get('/forgot-password')
html = response.get_data(as_text=True)
csrf = extract_csrf(html)
response = client.post(
    '/forgot-password',
    data={
        'csrf_token': csrf,
        'email': email,
        'username': username,
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Code envoyé' in html
assert DEV_MAILBOX_PATH.exists()
code = latest_reset_code()
assert code.isdigit()

# Reset password with code
csrf = extract_csrf(html)
response = client.post(
    '/reset-password',
    data={
        'csrf_token': csrf,
        'code': code,
        'password': new_password,
        'confirm_password': new_password,
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Mot de passe réinitialisé avec succès' in html

# Login with new password via username
csrf = extract_csrf(html)
response = client.post(
    '/login',
    data={
        'csrf_token': csrf,
        'username': username,
        'password': new_password,
    },
    follow_redirects=True,
)
html = response.get_data(as_text=True)
assert response.status_code == 200
assert 'Bonjour Jane' in html

print('ALL_TESTS_PASSED')
