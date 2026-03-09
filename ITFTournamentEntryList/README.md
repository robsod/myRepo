# ITFTournamentEntryList CLI

CLI Python che legge una entry list ITF da JSON, recupera la classifica corrente da API remota e genera un file Excel.

## Installazione su Linux

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Installazione su Windows (PowerShell)

```powershell
py -m venv venv
venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Utilizzo

```bash
python3 main.py players.json
```

## Output atteso

```text
Excel generated: ./ranking_output.xlsx
```

Il comando genera `ranking_output.xlsx` nella directory corrente con foglio `players` e colonne:
- Nome
- Cognome
- Priorita
- Classifica
