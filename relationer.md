
# Noter

## Fil relationer

| FIL 1          | Kolonne              | FIL 2       | Kolonne     |
| -------------- | -------------------- | ----------- | ----------- |
| CVR ENHED      | id                   | CVR Adresse | CVREnhedsId |
| CVR Virksomhed | id                   | CVR Adresse | CVREnhedsId |
| CVR Branche    | CVREnhedsId          | CVR Adresse | CVREnhedsId |
| CVR Adresse    | Adresse              | DAR         | id_lokalId  |
| BBR Enhed      | adresseIdentificerer | DAR         | id_lokalId  |

> Bekræftet mod datafilerne (kolonnerne findes og værdierne matcher).
> `CVREnhedsId` er nøglen i hele CVR-delen: CVR Enhed/Virksomhed bruger `id`, Branche bruger `CVREnhedsId`.

## Adressen er omdrejningspunktet

Det samme **adresse-UUID** optræder i tre filer under tre navne:

| Fil         | Kolonne              |
| ----------- | -------------------- |
| DAR         | id_lokalId           |
| CVR Adresse | Adresse              |
| BBR Enhed   | adresseIdentificerer |

Derfor kan en **virksomhed (CVR)** kobles til en **bygningsenhed (BBR)** via den fælles adresse:

```text
CVR ENHED.id ──< CVR Adresse.CVREnhedsId
                 CVR Adresse.Adresse ───┐
                                        ├── = DAR.id_lokalId (læsbar adresse)
BBR Enhed.adresseIdentificerer ─────────┘
```

`<` markerer "mange til en": flere CVR-enheder og flere BBR-enheder kan dele samme adresse.

## Kæden i data_filter.py

| Funktion                    | Gør                                                             | Join                                              |
| --------------------------- | --------------------------------------------------------------- | ------------------------------------------------- |
| `filter_cvr_address_aarhus` | CVR Adressering → kun `CVRAdresse_kommunekode == "751"` (Aarhus) | (filter, ingen join)                              |
| `filter_cvr_enhed`          | CVR Enhed der er aktiv og har adresse i Aarhus                   | `id` ∈ Aarhus-`CVREnhedsId` + `status == "aktiv"` |
| `filter_dar_cvr`            | DAR-adresser for Aarhus CVR-adresser                            | `id_lokalId` ∈ Aarhus-`Adresse`                   |
| `filter_bbr_cvr`            | BBR-enheder for Aarhus CVR-adresser                             | `adresseIdentificerer` ∈ Aarhus-`Adresse`         |
| `join_noegledata`           | Samler nøgledata: virksomhed + branche ↔ BBR-anvendelse pr. adresse | se "Nøgledata-join" nedenfor                   |

## Nøgledata

| FIL            | Kolonne                  | Data                         |
| -------------- | ------------------------ | ---------------------------- |
| CVR Virksomhed | CVRNummer                | CVR-nummer (offentligt)      |
| CVR Branche    | vaerdi / vaerdiTekst     | Branchekode (DB07) + tekst   |
| DAR            | adressebetegnelse        | Adresse (læsbar)             |
| BBR enhed      | enh020EnhedensAnvendelse | Enhedsanvendelse (BBR-kode)  |

- **Branche `sekvens`**: `0` = hovedbranche, `1-3` = bibrancher. `join_noegledata` bruger kun hovedbranche.
- **Forskellige kodesystemer (uafklaret):** virksomhedens branche er en **DB07-branchekode** (fx `692000`), mens BBR-anvendelse er en **BBR-anvendelseskode** (fx `350`). De skal mappes mod hinanden senere.

## Nøgledata-join

Output: `Filtered/Noegledata_Aarhus.csv` — **én række pr. (virksomhed × adresse)** (~148k rækker).

Kolonner: `CVREnhedsId, CVRNummer, virksomhed_status, hovedbranche_kode, hovedbranche_tekst,
adresse_uuid, adressebetegnelse, bbr_antal_enheder, bbr_anvendelser`.

- **Hvorfor ikke én række pr. BBR-enhed?** En adresse-UUID dækker hele bygningens indgang —
  én adresse kan have tusindvis af BBR-enheder *og* tusindvis af CVR-virksomheder (værste tilfælde:
  2817 enheder × 5155 virksomheder = 14,5 mio. rækker alene). CVR ved kun adressen, ikke hvilken
  enhed virksomheden sidder i. Derfor **aggregeres** BBR pr. adresse: `bbr_antal_enheder` (antal) og
  `bbr_anvendelser` (distinkte anvendelseskoder, `;`-adskilt). 82 % af adresser har kun én kode.
- Rækker hvor både `hovedbranche_kode` og `bbr_anvendelser` er udfyldt (~99k) er dem der kan sammenlignes.

### Vigtige filtre / felter

- **Kommunekode 751 = Aarhus.** Findes i CVR Adresse som `CVRAdresse_kommunekode`; BBR-filen er allerede afgrænset til 0751.
- **CVR Enhed `status`**: filtrér på `"aktiv"` for kun aktive virksomheder.
- **`forretningsnoegletype`** (CVR Enhed) fortæller hvad `forretningsnoegle` indeholder — fx `CVREnhedsId` eller `pNummer`. Læs typen før du antager det er et CVR-nummer.
- **`CVREnhedsId`** (7–10 cifre) er det interne enheds-id, ikke det offentlige 8-cifrede CVR-nummer.
