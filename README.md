# Chemické vzorce pro Word

Doplněk do Wordu pro Mac i Windows. Vzorce píšeš obyčejně a on je upraví skutečným dolním a horním indexem.

| Napíšeš | Výsledek |
| --- | --- |
| `H2SO4` | H₂SO₄ |
| `Ca2+` | Ca²⁺ |
| `SO42-` | SO₄²⁻ |
| `CuSO4.5H2O` | CuSO₄·5H₂O |
| `CH3COOH` | CH₃COOH |
| `(C6H10O5)n` | (C₆H₁₀O₅)ₙ |
| `CnH2n+2` | CₙH₂ₙ₊₂ |
| `[Cu(NH3)4]2+` | [Cu(NH₃)₄]²⁺ |
| `[Ni(en)3]2+` | [Ni(en)₃]²⁺ |
| `SO4^2-` | SO₄²⁻ |
| `->` nebo `-->` | → |
| `<=>` | ⇌ |
| `<->` | ↔ |
| `CO2^` | CO₂↑ |
| `BaSO4v` | BaSO₄↓ |
| `3e-` | 3e⁻ |
| `235U` nebo `^13C` | ²³⁵U, ¹³C |
| `H2^18O` | H₂¹⁸O |

Bez stříšky se samy upraví jen známé izotopy jako 14C, 60Co, 131I nebo 235U, protože třeba 13C může být učebna. Skupenství (aq), (s), (l) a (g) zůstává obyčejným písmem.

## Instalace

Návod pro Word na webu, Mac i Windows: https://5hatoshi.github.io/chem-formulas-word/

## Používání

- **Automaticky při psaní:** vzorec se upraví po napsání mezery nebo interpunkce. Vypíná se v panelu Domů → Nastavení vzorců.
- **Ručně:** označ text a stiskni `⌘⇧⌥H` na Macu nebo `Ctrl+Alt+Shift+H` na Windows, případně použij Domů → Upravit vzorce.
- **Celý dokument:** tlačítko v panelu upraví všechny vzorce v textu i v tabulkách. Hotové nechá být.
- **Výjimky:** slova zapsaná v panelu se neupravují, dokud neoznačíš jedno z nich a neupravíš ho ručně.

Automatika záměrně nechává být běžný text jako A4, MP3, B2B, B12, SN2 nebo O2 Arena. Když označíš jediný výraz a použiješ zkratku, upraví se i B12.

Úprava trvá asi sekundu, protože doplněk si s Wordem vyměňuje data a Word odpovídá s prodlevou. Zkratka nemusí čekat, až si doplněk změny všimne.

## Vývoj

```bash
npm install
```

```bash
npm test
```

```bash
npm run icons
```

```bash
npm run certs
```

```bash
npm run dev
```

`npm run certs` přidá do systému důvěryhodný vývojový certifikát, takže si vyžádá heslo. Stačí to spustit jednou.

## Načtení do Wordu na Macu

Doplněk běží z `https://5hatoshi.github.io/chem-formulas-word/`, takže lokální server není potřeba. Zkopíruj manifest a restartuj Word:

```bash
mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef && cp addin/manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/chem-formulas-word.xml
```

## Zveřejnění změn

Po nahrání do `main` spustí GitHub testy, a když projdou, nasadí složku `addin` na GitHub Pages a ověří živou verzi. Postup je v `.github/workflows/deploy.yml`. Ručně jde nasadit takhle:

```bash
npm run deploy
```

Pro vývoj bez zveřejnění vytvoř `manifest.dev.xml`, načti ho do Wordu místo `addin/manifest.xml` a spusť `npm run dev`:

```bash
npm run manifest:dev
```

## Struktura

- `addin/src/formula.js`: rozpoznání vzorců, bez závislosti na Wordu
- `addin/src/elements.js`, `addin/src/isotope.js`: značky prvků a rozpoznání izotopů
- `addin/src/planner.js`: rozhodnutí, co upravit
- `addin/src/exceptions.js`: čtení výjimek z panelu
- `addin/src/word.js`: zápis do dokumentu a automatika
- `addin/taskpane.*`: panel a registrace zkratky
- `addin/manifest.xml`, `addin/shortcuts.json`: popis doplňku pro Word
- `addin/index.html`: instalační stránka
