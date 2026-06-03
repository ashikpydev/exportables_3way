# exportables_3way

A Stata command to automate publication-ready 3-way cross-tabulations and export them directly to Excel. Supports both single-select and multi-select variables with mathematical rounding alignment.

## Installation
```stata
net install exportables_3way, from("https://raw.githubusercontent.com/ashikpydev/exportables_3way/main/") replace
```

## Syntax
```stata
exportables_3way [varlist], using(filename) by(varname) strata(varname)
```
* `using()`: Target Excel file (e.g., "Output.xlsx")
* `by()`: Primary group variable (e.g., treatment/control)
* `strata()`: Secondary sub-group variable (e.g., urban/rural)

## Example
```stata
exportables_3way b1 b2 b3, using("Report.xlsx") by(group) strata(resp_type)
```

## Author
**Ashiqur Rahman Rony**
Officer, Data Analytics
Development Research Initiative (dRi)
Email: ashiqurrahman.stat@gmail.com, ashiqur.rahman@dri-int.org