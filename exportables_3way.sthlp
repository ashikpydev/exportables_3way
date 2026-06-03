.-
help for exportables_3way
.-

Title
-----
exportables_3way -- Generates publication-ready 3-way cross-tabulations exported to Excel.


Syntax
------
exportables_3way [varlist], using(filename) by(varname) strata(varname)


Description
-----------
exportables_3way automates the generation of 3-way tables for both single-select 
and multi-select variables. It automatically handles rounding alignment to prevent 
column percentages from deviating from a perfect 100% total due to rounding.


Options
-------
using(filename)       Specifies the target Excel sheet output file destination (*.xlsx).
by(varname)           Defines the primary stratification grouping variable (e.g., treatment status).
strata(varname)       Defines the secondary layer variable (e.g., region or geographic type).


Examples
--------
* 1. Export tables for all eligible variables in the dataset:
  . exportables_3way, using("Project_Tables.xlsx") by(group) strata(resp_type)

* 2. Export tables for specific enterprise type variables:
  . exportables_3way b1 b2 b3, using("Enterprise_Analysis.xlsx") by(group) strata(resp_type)


Author
------
Ashiqur Rahman Rony
Officer, Data Analytics
Development Research Initiative (dRi)
Email: ashiqurrahman.stat@gmail.com, ashiqur.rahman@dri-int.org