# DBAASP Data Scraping

Output directory for all results: `~/Documents/dbaasp/` (literal path, no "s")

## Testing

For quick tests, use `limit=5` — results go to `test_output/` subdirectory (`test_output.xlsx` + `test_output/images/`)

## Python Setup

```bash
python3 -m pip install --user --break-system-packages openpyxl Pillow requests
```

## DBAASP API v4

Base: `https://dbaasp.org`

| Purpose | Endpoint |
|---------|----------|
| Search peptides | `GET /peptides` |
| Single peptide details | `GET /peptides/{id}` |
| Presigned image URL | `GET /peptides/{id}/mds-models/secondary-structure` (returns raw URL string) |

### Search filters (user's standard query)

Filter targets Gram+ and Gram- peptides active against E. coli ATCC 25922 and S. aureus ATCC 25923, with MD structural models and hemolytic/cytotoxic data:

- `complexity.value=Monomer`
- `synthesisType.value=Ribosomal`
- `nTerminus.value=without_n_terminus`
- `cTerminus.value=without_c_terminus`
- `unusualAminoAcid.value=without_modification`
- `threeDStructure.value=md_model`
- `targetGroup.value=Gram+` & `targetGroup.value=Gram-`
- `targetSpecies.value=Escherichia%20coli%20ATCC%2025922` & `targetSpecies.value=Staphylococcus%20aureus%20ATCC%2025923`
- `hemolyticAndCytotoxicActivitie.value=on`
- `sequenceLength.value=1-50`

### Pagination

Use `limit` (max ~200) and `offset` parameters. Response includes `totalCount` and `data[]`.

### Search result fields

`id` (numeric), `dbaaspId`, `sequence`, `sequenceLength`, `name`, `nTerminus`, `cTerminus`, `pdb`, `pubchemCid`, `complexity`, `synthesisType`

### Individual peptide (`GET /peptides/{id}`)

Adds `structureModel` with filenames: `secondaryStructure`, `representativeStructure`, `selfConsistency`, etc.

### Presigned image URLs

- Endpoint returns a short-lived (5 min) presigned S3 URL
- S3 bucket: `dbaasp-data-prod` (us-east-1), key pattern: `{id}/{id}_secondary_structure.png`
- Must download images immediately; URLs expire

## Output format

- Excel (`.xlsx`) with columns: `ID`, `Sequence`, `Length`, embedded secondary structure image
- Images saved to `~/Documents/dbaasp/images/{id}.png`

## Known issues

- `openpyxl` row heights need manual adjustment (~180px) when embedding images
- Excel image embedding uses `openpyxl.drawing.image.Image` anchored to a cell
- Rate limiting: add 0.1-0.3s delay between requests
- The 3D structure filter (`threeDStructure.value=md_model`) may reduce result count vs unfiltered search
