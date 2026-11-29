# Panettoni Post Cresima 2026: installazione

## 1. Foglio Google + Apps Script

1. Su Google Drive crea un foglio nuovo: **Panettoni Post Cresima 2026**.
2. Menu **Estensioni > Apps Script**.
3. Cancella il codice di esempio e incolla tutto il contenuto di `Code.gs`. Salva.
4. In alto scegli la funzione **setup** e premi **Esegui**. Autorizza l'accesso con il tuo account. Nel foglio compaiono i fogli Config, Vendite, Scorte e Padrini.
5. Nel foglio **Config** scrivi il PIN dei padrini in B1 (al posto di CAMBIAMI). Finché resta CAMBIAMI, la pagina non funziona.
6. In Apps Script: **Esegui il deployment > Nuovo deployment**
   - Tipo: **App web**
   - Esegui come: **Me**
   - Chi ha accesso: **Chiunque**
7. Copia l'URL che finisce con `/exec`.

## 2. Collegare la pagina

Nel repository apri `panettoni/index.html`, clicca la matita e incolla l'URL qui:

```js
const API_URL = 'https://script.google.com/macros/s/.../exec';
```

Poi **Commit changes**. Con API_URL vuoto la pagina gira in modalità anteprima, con dati finti.

## 3. GitHub Pages (una volta sola)

**Settings > Pages**: Source **Deploy from a branch**, branch **main**, cartella **/ (root)** > Save.
Dopo un paio di minuti la pagina è su https://postcresima-sacrocuore-roseto.github.io/panettoni/

## Gestione quotidiana

- **Scorte**: si cambiano nel foglio Scorte, colonna B.
- **Bonifici**: nel foglio Padrini spunta "Bonifico fatto" e metti la data.
- **Chiudere le vendite**: nel foglio Config metti NO in B3.
- **Vendite sbagliate**: ogni padrino può annullare le sue dalla pagina. La riga resta nel foglio, barrata e segnata come "annullata".
- **Cambiare il PIN**: si cambia in Config B1. Al primo accesso la pagina lo richiede di nuovo.
- **Se modifichi Code.gs**: Esegui il deployment > Gestisci deployment > matita > Versione: Nuova versione. Così l'URL resta lo stesso.
