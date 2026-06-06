*! version 3.4.1
*! exportables_3way.ado
*! Author: Ashiqur Rahman Rony
*! Email: ashiqurrahman.stat@gmail.com
*! Organization: Development Research Initiative (dRi)

capture program drop exportables_3way
program define exportables_3way
    version 17
    syntax [varlist] , using(string) by(varname numeric) strata(varname)

    * ----------------------------------------------------------------
    * STEP 1: RESOLVE VARLIST
    * ----------------------------------------------------------------
    if "`varlist'" == "" {
        quietly ds
        local varlist `r(varlist)'
    }

    * ----------------------------------------------------------------
    * STEP 2: ALIGN VALUE LABELS
    * ----------------------------------------------------------------
    foreach var of local varlist {
        capture confirm variable `var'
        if _rc continue
        local vlbl : value label `var'
        if "`vlbl'" != "" {
            capture label copy `vlbl' `var'
            quietly label values `var' `var'
        }
    }

    * ----------------------------------------------------------------
    * STEP 3: COLUMN LETTER ARRAY
    * ----------------------------------------------------------------
    local letters ""
    foreach first in "" A B C D E F G H {
        foreach second in A B C D E F G H I J K L M N O P Q R S T U V W X Y Z {
            local letters "`letters' `first'`second'"
        }
    }

    * ----------------------------------------------------------------
    * STEP 4: LEVELS & COLUMN POSITIONS
    * ----------------------------------------------------------------
    quietly levelsof `by',     local(by_levels)
    quietly levelsof `strata', local(strata_levels)
    local n_by     : word count `by_levels'
    local n_strata : word count `strata_levels'

    local cols_per_group  = `n_strata' * 2
    local control_total_col = 3 + (`n_by' * `cols_per_group')
    local treat_total_col   = `control_total_col' + 2
    local grand_total_col   = `treat_total_col' + 2

    local ct_n_let : word `control_total_col'      of `letters'
    local ct_p_let : word `=`control_total_col'+1' of `letters'
    local tt_n_let : word `treat_total_col'        of `letters'
    local tt_p_let : word `=`treat_total_col'+1'   of `letters'
    local gt_n_let : word `grand_total_col'        of `letters'
    local gt_p_let : word `=`grand_total_col'+1'   of `letters'

    * ----------------------------------------------------------------
    * STEP 5: PRE-SCAN
    * ----------------------------------------------------------------
    quietly ds
    local allvars `r(varlist)'

    local eligible_vars  ""
    local eligible_types ""

    foreach v of local varlist {
        capture confirm variable `v'
        if _rc continue
        if "`v'" == "`by'" | "`v'" == "`strata'" continue

        local children ""
        foreach c of local allvars {
            if strpos("`c'", "`v'_") == 1 & !regexm("`c'", ".*(_oth|_rank).*$") {
                capture confirm numeric variable `c'
                if !_rc local children `children' `c'
            }
        }

        if "`children'" != "" {
            local eligible_vars   `eligible_vars' `v'
            local eligible_types  `eligible_types' multi
            local children_`v'   `children'
        }
        else {
            local valuelabel : value label `v'
            if "`valuelabel'" != "" {
                local eligible_vars  `eligible_vars' `v'
                local eligible_types `eligible_types' single
                local children_`v'
            }
        }
    }

    local n_eligible : word count `eligible_vars'

    * ----------------------------------------------------------------
    * SETUP EXCEL
    * ----------------------------------------------------------------
    quietly putexcel set "`using'", replace sheet("3Way_Analysis")
    local row        = 1
    local tablecount = 0

    * ----------------------------------------------------------------
    * PROGRESS DISPLAY
    * ----------------------------------------------------------------
    di as txt "{hline 65}"
    di as txt "  exportables_3way v3.4.1"
    di as txt "  Eligible variables : " as result `n_eligible'
    di as txt "  By variable        : " as result "`by'"
    di as txt "  Strata variable    : " as result "`strata'"
    di as txt "  Output file        : " as result "`using'"
    di as txt "{hline 65}"

    * ----------------------------------------------------------------
    * STYLES
    * ----------------------------------------------------------------
    local hdr  font("Garamond", 10) bold border(all)
    local dat  font("Garamond", 10) border(all)
    local nfmt nformat("#,##0")
    local pfmt nformat("0.00")

    * ----------------------------------------------------------------
    * MAIN LOOP
    * ----------------------------------------------------------------
    local processed = 0
    local type_idx  = 0

    foreach v of local eligible_vars {

        local ++type_idx
        local vtype : word `type_idx' of `eligible_types'
        local children `children_`v''

        local vlabel : variable label `v'
        if "`vlabel'" == "" local vlabel "`v'"

        local ++processed
        di as txt "  [" as result "`processed'" as txt "/" ///
            as result "`n_eligible'" as txt "] Processing: " ///
            as result "`v'" as txt " (`vlabel')"

        * ============================================================
        * 3-TIER HEADER
        * ============================================================

        * TIER 1
        quietly putexcel A`row' = "Variable",        `hdr'
        quietly putexcel B`row' = "Option/Category", `hdr'

        local col_idx = 3
        foreach b of local by_levels {
            local blbl : label (`by') `b'
            if "`blbl'" == "" local blbl "Group `b'"
            local s_let : word `col_idx'                          of `letters'
            local e_let : word `=`col_idx' + `cols_per_group' - 1' of `letters'
            quietly putexcel `s_let'`row':`e_let'`row', merge
            quietly putexcel `s_let'`row' = "`blbl'", `hdr'
            local col_idx = `col_idx' + `cols_per_group'
        }
        quietly putexcel `ct_n_let'`row':`ct_p_let'`row', merge
        quietly putexcel `ct_n_let'`row' = "Total Control", `hdr'
        quietly putexcel `tt_n_let'`row':`tt_p_let'`row', merge
        quietly putexcel `tt_n_let'`row' = "Total Treatment", `hdr'
        quietly putexcel `gt_n_let'`row':`gt_p_let'`row', merge
        quietly putexcel `gt_n_let'`row' = "Grand Total", `hdr'
        local ++row

        * TIER 2
        quietly putexcel A`row' = "", `hdr'
        quietly putexcel B`row' = "", `hdr'

        local col_idx = 3
        foreach b of local by_levels {
            foreach s of local strata_levels {
                local slbl : label (`strata') `s'
                if "`slbl'" == "" local slbl "Strata `s'"
                local s_let : word `col_idx'      of `letters'
                local e_let : word `=`col_idx'+1' of `letters'
                quietly putexcel `s_let'`row':`e_let'`row', merge
                quietly putexcel `s_let'`row' = "`slbl'", `hdr'
                local col_idx = `col_idx' + 2
            }
        }
        quietly putexcel `ct_n_let'`row':`ct_p_let'`row', merge
        quietly putexcel `ct_n_let'`row' = "", `hdr'
        quietly putexcel `tt_n_let'`row':`tt_p_let'`row', merge
        quietly putexcel `tt_n_let'`row' = "", `hdr'
        quietly putexcel `gt_n_let'`row':`gt_p_let'`row', merge
        quietly putexcel `gt_n_let'`row' = "", `hdr'
        local ++row

        * TIER 3
        quietly putexcel A`row' = "", `hdr'
        quietly putexcel B`row' = "", `hdr'

        local col_idx = 3
        foreach b of local by_levels {
            foreach s of local strata_levels {
                local n_let : word `col_idx'      of `letters'
                local p_let : word `=`col_idx'+1' of `letters'
                quietly putexcel `n_let'`row' = "n", `hdr'
                quietly putexcel `p_let'`row' = "%", `hdr'
                local col_idx = `col_idx' + 2
            }
        }
        quietly putexcel `ct_n_let'`row' = "n", `hdr'
        quietly putexcel `ct_p_let'`row' = "%", `hdr'
        quietly putexcel `tt_n_let'`row' = "n", `hdr'
        quietly putexcel `tt_p_let'`row' = "%", `hdr'
        quietly putexcel `gt_n_let'`row' = "n", `hdr'
        quietly putexcel `gt_p_let'`row' = "%", `hdr'
        local ++row

        * ============================================================
        * CASE A: MULTI-SELECT
        * ============================================================
        if "`vtype'" == "multi" {

            local n_children  : word count `children'
            local block_rows  = `n_children' + 1
            local var_end_row = `row' + `block_rows' - 1

            quietly putexcel A`row':A`var_end_row', merge
            quietly putexcel A`row' = "`v' (`vlabel')", `hdr'

            * Denominators
            quietly {
                capture drop __tmp_case
                gen byte __tmp_case = 0
                foreach c of local children {
                    replace __tmp_case = 1 if `c' == 1
                }
                foreach b of local by_levels {
                    foreach s of local strata_levels {
                        count if __tmp_case == 1 & `by'==`b' & `strata'==`s'
                        local denom_`b'_`s' = r(N)
                    }
                }
                foreach b of local by_levels {
                    local denom_`b'_total = 0
                    foreach s of local strata_levels {
                        local denom_`b'_total = `denom_`b'_total' + `denom_`b'_`s''
                    }
                }
                count if __tmp_case == 1
                local denom_grand = r(N)
                drop __tmp_case
            }

            foreach c of local children {
                local clabel : variable label `c'
                if "`clabel'" == "" local clabel "`c'"

                quietly putexcel B`row' = "`clabel'", `dat'

                local col_idx = 3
                foreach b of local by_levels {
                    foreach s of local strata_levels {
                        quietly count if `c'==1 & `by'==`b' & `strata'==`s'
                        local freq = r(N)
                        local pct  = cond(`denom_`b'_`s''>0, round(100*`freq'/`denom_`b'_`s'', 0.01), 0)
                        local n_let : word `col_idx'      of `letters'
                        local p_let : word `=`col_idx'+1' of `letters'
                        quietly putexcel `n_let'`row' = `freq', `dat' `nfmt'
                        quietly putexcel `p_let'`row' = `pct',  `dat' `pfmt'
                        local col_idx = `col_idx' + 2
                    }
                }

                * Total Control & Total Treatment
                local b_idx = 1
                foreach b of local by_levels {
                    local freq_b = 0
                    foreach s of local strata_levels {
                        quietly count if `c'==1 & `by'==`b' & `strata'==`s'
                        local freq_b = `freq_b' + r(N)
                    }
                    local pct_b = cond(`denom_`b'_total'>0, round(100*`freq_b'/`denom_`b'_total', 0.01), 0)
                    local n_let = cond(`b_idx'==1, "`ct_n_let'", "`tt_n_let'")
                    local p_let = cond(`b_idx'==1, "`ct_p_let'", "`tt_p_let'")
                    quietly putexcel `n_let'`row' = `freq_b', `dat' `nfmt'
                    quietly putexcel `p_let'`row' = `pct_b',  `dat' `pfmt'
                    local ++b_idx
                }

                * Grand Total
                quietly count if `c'==1
                local freq_g = r(N)
                local pct_g  = cond(`denom_grand'>0, round(100*`freq_g'/`denom_grand', 0.01), 0)
                quietly putexcel `gt_n_let'`row' = `freq_g', `dat' `nfmt'
                quietly putexcel `gt_p_let'`row' = `pct_g',  `dat' `pfmt'
                local ++row
            }

            * Valid cases row
            quietly putexcel B`row' = "Valid cases", `hdr'
            local col_idx = 3
            foreach b of local by_levels {
                foreach s of local strata_levels {
                    local n_let : word `col_idx'      of `letters'
                    local p_let : word `=`col_idx'+1' of `letters'
                    quietly putexcel `n_let'`row' = `denom_`b'_`s'', `hdr' `nfmt'
                    quietly putexcel `p_let'`row' = "", `hdr'
                    local col_idx = `col_idx' + 2
                }
            }
            local b_idx = 1
            foreach b of local by_levels {
                local n_let = cond(`b_idx'==1, "`ct_n_let'", "`tt_n_let'")
                local p_let = cond(`b_idx'==1, "`ct_p_let'", "`tt_p_let'")
                quietly putexcel `n_let'`row' = `denom_`b'_total', `hdr' `nfmt'
                quietly putexcel `p_let'`row' = "", `hdr'
                local ++b_idx
            }
            quietly putexcel `gt_n_let'`row' = `denom_grand', `hdr' `nfmt'
            quietly putexcel `gt_p_let'`row' = "", `hdr'

            local ++row
            local ++row
            local ++tablecount
        }

        * ============================================================
        * CASE B: SINGLE-SELECT
        * ============================================================
        else {
            local valuelabel : value label `v'
            quietly levelsof `v', local(options)
            local n_opts : word count `options'

            local block_rows  = `n_opts' + 1
            local var_end_row = `row' + `block_rows' - 1

            quietly putexcel A`row':A`var_end_row', merge
            quietly putexcel A`row' = "`v' (`vlabel')", `hdr'

            * First pass: compute all freqs, pcts, residuals
            foreach b of local by_levels {
                foreach s of local strata_levels {
                    quietly count if !missing(`v') & `by'==`b' & `strata'==`s'
                    local denom_`b'_`s' = r(N)
                    local sum_`b'_`s'     = 0
                    local maxfreq_`b'_`s' = -1
                    local maxopt_`b'_`s'  = .
                    foreach opt of local options {
                        quietly count if `v'==`opt' & `by'==`b' & `strata'==`s'
                        local f = r(N)
                        local p = cond(`denom_`b'_`s''>0, round(100*`f'/`denom_`b'_`s'', 0.01), 0)
                        local f_`b'_`s'_`opt' = `f'
                        local p_`b'_`s'_`opt' = `p'
                        local sum_`b'_`s' = `sum_`b'_`s'' + `p'
                        if `f' > `maxfreq_`b'_`s'' {
                            local maxfreq_`b'_`s' = `f'
                            local maxopt_`b'_`s'  = `opt'
                        }
                    }
                    local resid_`b'_`s' = round(100 - `sum_`b'_`s'', 0.01)
                }
            }

            * Group totals (Control & Treatment)
            foreach b of local by_levels {
                quietly count if !missing(`v') & `by'==`b'
                local denom_`b'_total = r(N)
                local sum_`b'_total = 0
                local maxfreq_`b'_total = -1
                local maxopt_`b'_total = .
                foreach opt of local options {
                    quietly count if `v'==`opt' & `by'==`b'
                    local f = r(N)
                    local p = cond(`denom_`b'_total'>0, round(100*`f'/`denom_`b'_total', 0.01), 0)
                    local f_`b'_total_`opt' = `f'
                    local p_`b'_total_`opt' = `p'
                    local sum_`b'_total = `sum_`b'_total' + `p'
                    if `f' > `maxfreq_`b'_total' {
                        local maxfreq_`b'_total = `f'
                        local maxopt_`b'_total = `opt'
                    }
                }
                local resid_`b'_total = round(100 - `sum_`b'_total', 0.01)
            }

            * Grand total
            quietly count if !missing(`v')
            local denom_grand   = r(N)
            local sum_grand     = 0
            local maxfreq_grand = -1
            local maxopt_grand  = .
            foreach opt of local options {
                quietly count if `v'==`opt'
                local f = r(N)
                local p = cond(`denom_grand'>0, round(100*`f'/`denom_grand', 0.01), 0)
                local f_grand_`opt' = `f'
                local p_grand_`opt' = `p'
                local sum_grand = `sum_grand' + `p'
                if `f' > `maxfreq_grand' {
                    local maxfreq_grand = `f'
                    local maxopt_grand  = `opt'
                }
            }
            local resid_grand = round(100 - `sum_grand', 0.01)

            * Second pass: write rows
            foreach opt of local options {
                local lbl : label (`valuelabel') `opt'
                if "`lbl'" == "" local lbl "`opt'"

                quietly putexcel B`row' = "`lbl'", `dat'

                local col_idx = 3
                foreach b of local by_levels {
                    foreach s of local strata_levels {
                        local fv = `f_`b'_`s'_`opt''
                        local pv = `p_`b'_`s'_`opt''
                        if `opt'==`maxopt_`b'_`s'' local pv = `pv' + `resid_`b'_`s''
                        local n_let : word `col_idx'      of `letters'
                        local p_let : word `=`col_idx'+1' of `letters'
                        quietly putexcel `n_let'`row' = `fv', `dat' `nfmt'
                        quietly putexcel `p_let'`row' = `pv', `dat' `pfmt'
                        local col_idx = `col_idx' + 2
                    }
                }

                * Control & Treatment Totals
                local b_idx = 1
                foreach b of local by_levels {
                    local fv = `f_`b'_total_`opt''
                    local pv = `p_`b'_total_`opt''
                    if `opt'==`maxopt_`b'_total' local pv = `pv' + `resid_`b'_total'
                    local n_let = cond(`b_idx'==1, "`ct_n_let'", "`tt_n_let'")
                    local p_let = cond(`b_idx'==1, "`ct_p_let'", "`tt_p_let'")
                    quietly putexcel `n_let'`row' = `fv', `dat' `nfmt'
                    quietly putexcel `p_let'`row' = `pv', `dat' `pfmt'
                    local ++b_idx
                }

                * Grand Total
                local fv = `f_grand_`opt''
                local pv = `p_grand_`opt''
                if `opt'==`maxopt_grand' local pv = `pv' + `resid_grand'
                quietly putexcel `gt_n_let'`row' = `fv', `dat' `nfmt'
                quietly putexcel `gt_p_let'`row' = `pv', `dat' `pfmt'
                local ++row
            }

            * Total row
            quietly putexcel B`row' = "Total", `hdr'
            local col_idx = 3
            foreach b of local by_levels {
                foreach s of local strata_levels {
                    local n_let : word `col_idx'      of `letters'
                    local p_let : word `=`col_idx'+1' of `letters'
                    quietly putexcel `n_let'`row' = `denom_`b'_`s'', `hdr' `nfmt'
                    quietly putexcel `p_let'`row' = 100, `hdr' `pfmt'
                    local col_idx = `col_idx' + 2
                }
            }
            local b_idx = 1
            foreach b of local by_levels {
                local n_let = cond(`b_idx'==1, "`ct_n_let'", "`tt_n_let'")
                local p_let = cond(`b_idx'==1, "`ct_p_let'", "`tt_p_let'")
                quietly putexcel `n_let'`row' = `denom_`b'_total', `hdr' `nfmt'
                quietly putexcel `p_let'`row' = 100, `hdr' `pfmt'
                local ++b_idx
            }
            quietly putexcel `gt_n_let'`row' = `denom_grand', `hdr' `nfmt'
            quietly putexcel `gt_p_let'`row' = 100, `hdr' `pfmt'

            local ++row
            local ++row
            local ++tablecount
        }
    }

    * ----------------------------------------------------------------
    * DONE
    * ----------------------------------------------------------------
    di as txt "{hline 65}"
    di as result "  EXPORT COMPLETED"
    di as txt "  Tables : " as result `tablecount' ///
        as txt "  |  File : " as result "`using'"
    di as txt "{hline 65}"
end
