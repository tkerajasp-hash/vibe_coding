import requests
from msal import PublicClientApplication
from io import StringIO
import polars as pl
from F1_exploration.LocalImportModule import FileImporter 

class CloudFileImporter(FileImporter):
    def __init__(self, client_id, tenant_id="common", **kwargs):
        super().__init__(**kwargs)
        self.client_id = client_id
        self.tenant_id = tenant_id
        self.scope = ["Files.Read"]

    def import_csv_from_onedrive_online(self, relative_path_onedrive, separator=","):
        token = self._get_access_token()
        url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{relative_path_onedrive}:/content"
        headers = {"Authorization": f"Bearer {token}"}

        response = requests.get(url, headers=headers)
        if response.status_code != 200:
            raise FileNotFoundError(f"Erreur : {response.status_code} - {response.text}")

        return pl.read_csv(StringIO(response.text), separator=separator)

    def _get_access_token(self):
        if not self.client_id:
            raise ValueError("client_id requis pour l'accès à OneDrive online")

        app = PublicClientApplication(
            client_id=self.client_id,
            authority=f"https://login.microsoftonline.com/{self.tenant_id}"
        )
        result = app.acquire_token_interactive(scopes=self.scope)
        if "access_token" not in result:
            raise Exception("Échec de l'authentification")
        return result["access_token"]


if __name__=="__main__":
    client_id = "mon_d_client"
    importer = CloudFileImporter(client_id="mon_ID")
    df2 = importer.import_csv_from_onedrive_online("/Documentschemin vers le fichier.csv")