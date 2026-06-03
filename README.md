# Generatore di Partite IVA in Excel Script

Questo progetto contiene una versione in **Excel Script** di uno script Python che genera numeri di **Partita IVA** italiani a partire da una provincia selezionata che avevo creato anni fa.

Lo script:

- associa la **provincia** scelta a un **codice ufficio**;
- genera uno o più numeri di **Partita IVA** con progressivo casuale;
- calcola la **cifra di controllo** finale;
- scrive il risultato su un **nuovo foglio di lavoro** in Excel chiamato **`Risultato_scegli_prov`**.

## Funzionalità

Lo script Excel Script esegue le seguenti operazioni:

1. riceve in input:
   - `provinciaScelta`: un numero intero da **1 a 97**;
   - `quantita`: il numero di Partite IVA da generare (**da 1 a 100**);
2. recupera il **codice ufficio** associato alla provincia scelta;
3. genera il numero di Partita IVA nel formato:
   - **7 cifre** di progressivo casuale
   - **3 cifre** di codice ufficio provincia
   - **1 cifra** di controllo
4. crea (o svuota, se esiste già) il foglio **`Risultato_scegli_prov`**;
5. scrive nel foglio:
   - indice provincia;
   - nome provincia;
   - codice ufficio;
   - elenco delle Partite IVA generate.

## Struttura logica

La logica deriva dalle seguenti funzioni del progetto originale Python:

- `scegli_prov()` → selezione provincia;
- `db_prov()` → mappatura provincia → codice ufficio;
- `calcola_iva()` → generazione della Partita IVA;
- `num_pari()` e `num_dispari()` → calcolo parziale della cifra di controllo;
- `check_number()` → calcolo finale del check digit.

Nella versione Excel Script, l'input interattivo da console è stato sostituito da **parametri della funzione `main`**, così lo script può essere eseguito direttamente da Excel.

## Requisiti

- Microsoft Excel con supporto a **Office Scripts / Automate**
- Un file Excel in cui incollare ed eseguire lo script

## Come usare lo script

### 1. Aprire Excel
Apri il file Excel in cui vuoi usare lo script.

### 2. Creare un nuovo script
Vai nella scheda **Automate** e seleziona **New Script**.

### 3. Incollare il codice
Incolla nel nuovo script il codice TypeScript / Excel Script del progetto.

### 4. Impostare i parametri
La funzione principale ha questa forma:

```typescript
function main(
  workbook: ExcelScript.Workbook,
  provinciaScelta: number = 53,
  quantita: number = 10
): string[]
```

- `provinciaScelta`: numero della provincia (da 1 a 97)
- `quantita`: quantità di Partite IVA da generare (da 1 a 100)

### 5. Eseguire lo script
Esegui lo script da Excel.

### 6. Leggere il risultato
Lo script creerà (o aggiornerà) un foglio chiamato:

```text
Risultato_scegli_prov
```

All'interno troverai:

- la provincia selezionata;
- il codice ufficio associato;
- l'elenco delle Partite IVA generate.

## Esempio d'uso

Se esegui lo script con:

- `provinciaScelta = 53`
- `quantita = 5`

verrà usata la provincia **MODENA** e il risultato sarà scritto nel foglio **`Risultato_scegli_prov`** con 5 Partite IVA generate.

## Validazioni

Lo script include controlli sugli input:

- la provincia deve essere compresa tra **1 e 97**;
- la quantità deve essere compresa tra **1 e 100**.

In caso di valori non validi, lo script genera un errore esplicativo.

## Note

- I numeri di Partita IVA generati sono prodotti tramite logica algoritmica e progressivo casuale.
- Il progetto è utile a scopo di **test**, **studio**, **automazione Excel** e qualsiasi altro uso in Excel Script.

## Licenza

Questo progetto è distribuito con licenza **MIT**.

Consulta il file [LICENSE](LICENSE) per il testo completo della licenza.
