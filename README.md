# Dashboard Iklan DMF Pusat

Dashboard Streamlit untuk Google Sheet **Laporan Iklan DMF Pusat**. Tampilan hanya
memakai ringkasan operasional, bukan detail donatur.

## Data yang dibaca

- `Meta Ads Harian`
- `CS Harian`
- `Donasi`
- `Master CS`

## Menjalankan lokal

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Secrets untuk Streamlit Cloud

Di pengaturan aplikasi Streamlit Cloud, buka **Settings → Secrets** lalu isi:

```toml
SPREADSHEET_ID = "ISI_SPREADSHEET_ID_DMF_PUSAT"

GCP_SERVICE_ACCOUNT_JSON = '''
{
  "type": "service_account",
  "project_id": "...",
  "private_key_id": "...",
  "private_key": "ISI_PRIVATE_KEY_MELALUI_SECRETS\\n",
  "client_email": "nama-service-account@data-app-456601.iam.gserviceaccount.com",
  "client_id": "...",
  "auth_uri": "https://accounts.google.com/o/oauth2/auth",
  "token_uri": "https://oauth2.googleapis.com/token",
  "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
  "client_x509_cert_url": "...",
  "universe_domain": "googleapis.com"
}
'''

```

Dashboard Umum dan Portal User dapat dibuka tanpa login. Pada Portal User,
pengguna memilih nama CS dari dropdown dan hanya melihat ringkasan kinerjanya.
Portal bersifat hanya-baca dan tidak dapat mengubah data Google Sheet.

Cara di atas adalah yang paling mudah: tempel isi file JSON utuh di antara
`'''`. Alternatifnya, konfigurasi dapat ditulis sebagai tabel TOML:

```toml
SPREADSHEET_ID = "ISI_SPREADSHEET_ID_DMF_PUSAT"

[gcp_service_account]
type = "service_account"
project_id = "..."
private_key_id = "..."
private_key = "ISI_PRIVATE_KEY_MELALUI_SECRETS\\n"
client_email = "nama-service-account@project.iam.gserviceaccount.com"
client_id = "..."
auth_uri = "https://accounts.google.com/o/oauth2/auth"
token_uri = "https://oauth2.googleapis.com/token"
auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
client_x509_cert_url = "..."
universe_domain = "googleapis.com"
```

Bagikan Google Sheet dengan email `client_email` service account sebagai
**Viewer**. Jangan memasukkan file atau kunci service-account ke GitHub.

## Deploy

1. Buat repository GitHub privat lalu unggah isi folder ini.
2. Di Streamlit Cloud pilih **Create app** dan pilih repository tersebut.
3. Isi `app.py` sebagai Main file.
4. Masukkan Secrets di atas.
5. Deploy.
