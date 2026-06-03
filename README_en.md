# Italian VAT Number Generator in Excel Script

This project contains an **Excel Script** version of a Python script that generates Italian **VAT numbers** based on a selected province, which I created several years ago.

The script:

- maps the selected **province** to its corresponding **office code**;
- generates one or more **VAT numbers** using a random progressive number;
- calculates the final **check digit**;
- writes the output to a **new worksheet** in Excel named **`Risultato_scegli_prov`**.

## Features

The Excel Script performs the following operations:

1. accepts two input parameters:
   - `provinciaScelta`: an integer from **1 to 97**;
   - `quantita`: the number of VAT numbers to generate (**from 1 to 100**);
2. retrieves the **office code** associated with the selected province;
3. generates the VAT number in the following format:
   - **7 digits** random progressive number
   - **3 digits** province office code
   - **1 digit** check digit
4. creates (or clears, if it already exists) the worksheet **`Risultato_scegli_prov`**;
5. writes the following data into the worksheet:
   - province index;
   - province name;
   - office code;
   - list of generated VAT numbers.

## Original Logic

The logic comes from the original Python project and is based on the following functions:

- `scegli_prov()` → province selection;
- `db_prov()` → province to office code mapping;
- `calcola_iva()` → VAT number generation;
- `num_pari()` and `num_dispari()` → partial check digit calculation;
- `check_number()` → final check digit calculation.

In the Excel Script version, the interactive console input has been replaced with **parameters in the `main` function**, so the script can be run directly from Excel.

## Requirements

- Microsoft Excel with **Office Scripts / Automate** support
- An Excel workbook where you can paste and run the script

## How to Use

### 1. Open Excel
Open the Excel workbook where you want to use the script.

### 2. Create a New Script
Go to the **Automate** tab and select **New Script**.

### 3. Paste the Code
Paste the TypeScript / Excel Script code into the script editor.

### 4. Set the Parameters
The main function has the following signature:

```typescript
function main(
  workbook: ExcelScript.Workbook,
  provinciaScelta: number = 53,
  quantita: number = 10
): string[]
```

- `provinciaScelta`: province number (from 1 to 97)
- `quantita`: number of VAT numbers to generate (from 1 to 100)

### 5. Run the Script
Run the script from Excel.

### 6. Read the Output
The script will create (or update) a worksheet named:

```text
Risultato_scegli_prov
```

Inside the worksheet you will find:

- the selected province;
- the related office code;
- the list of generated VAT numbers.

## Example

If you run the script with:

- `provinciaScelta = 53`
- `quantita = 5`

it will use the province **MODENA** and write the result into the **`Risultato_scegli_prov`** worksheet with 5 generated VAT numbers.

## Validation

The script validates the input values:

- the province must be between **1 and 97**;
- the quantity must be between **1 and 100**.

If invalid values are provided, the script throws an explanatory error.

## Notes

- The generated VAT numbers are produced through algorithmic logic and a random progressive number.
- This project is useful for **testing**, **study**, **Excel automation**, and whatever scenarios you want.

## License

This project is distributed under the **MIT** license.

See the [LICENSE](LICENSE) file for the full license text.
