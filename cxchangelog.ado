*! version 0.1.6  20261227  Eric A. Booth, Sr Researcher, Texas 2036
*! cxchangelog: rebuild a cross-wave survey codebook from a long-format crosswalk
* 0.1.6  27dec2026  the check that an output file is not also an input file reads
*                   a leading ~ as the home folder and ignores the case of
*                   accented letters
* 0.1.5  27dec2026  wave names may contain apostrophes, dollar signs, and
*                   backticks (Spring '22)
* 0.1.4  27dec2026  a .csv saved as UTF-8 keeps its accented letters, and every
*                   .csv column is read as text, so ids keep leading zeros;
*                   an output file may not be the crosswalk or the compare()
*                   file
* 0.1.3  11dec2026  no usable rows: message and r(2000)
* 0.1.2  09nov2026  csv output quotes every string cell; a wave with only blank
*                   wordings counts as a wave
* 0.1.1  09nov2026  quoted cells in .csv crosswalks and compare() vintages may
*                   contain line breaks; stray-quote rule; strictquotes
* 0.1.0  06jul2026  first release
*
*  version 16.0: no feature above the 16.0 baseline is required; 16.0 is the
*  floor the package is tested against.  marksample is not used because the
*  command operates on an imported file, not on the data in memory (which are
*  preserved and restored untouched).

program define cxchangelog, rclass
    version 16.0

    syntax using/ , WAve(name) CONcept(name) WORDing(name)          ///
        [ OPTions(name) STudy(name) SUMmary COMPare(string)         ///
          OUT(string) CSV REPlace STRICTQuotes                   ///
          HIGHlight(string) CODE(string) ]
    mata: _cxc_plain("out")

    * ---- options deferred to a later release --------------------------------
    if `"`highlight'"' != "" {
        di as err "option highlight() is not implemented in cxchangelog 0.1.x; lifecycle highlighting is planned for v0.2"
        exit 198
    }
    if `"`code'"' != "" {
        di as err "option code() is not implemented in cxchangelog 0.1.x; lifecycle codes are planned for v0.2"
        exit 198
    }

    * ---- input file ----------------------------------------------------------
    confirm file `"`using'"'
    local dot = strrpos(`"`using'"', ".")
    local ext = cond(`dot' > 0, lower(substr(`"`using'"', `dot', .)), "")
    if !inlist("`ext'", ".xlsx", ".xls", ".csv") {
        di as err "cxchangelog reads .xlsx, .xls, or .csv crosswalk files"
        exit 198
    }

    * ---- compare() file, validated before any work ----------------------------
    if `"`compare'"' != "" {
        confirm file `"`compare'"'
        local pdot = strrpos(`"`compare'"', ".")
        local pext = cond(`pdot' > 0, lower(substr(`"`compare'"', `pdot', .)), "")
        if !inlist("`pext'", ".xlsx", ".xls", ".csv") {
            di as err "compare() must name a .xlsx, .xls, or .csv file"
            exit 198
        }
    }

    * ---- output names ----------------------------------------------------------
    * out() is a stub: any .xlsx/.xls/.csv extension the user typed is stripped.
    * Default stub is the input filename with _codebook appended.
    if `"`out'"' == "" local out = substr(`"`using'"', 1, `dot' - 1) + "_codebook"
    foreach e in .xlsx .xls .csv {
        local le = strlen("`e'")
        if lower(substr(`"`out'"', -`le', .)) == "`e'" {
            local out = substr(`"`out'"', 1, strlen(`"`out'"') - `le')
        }
    }
    local ncheck 0
    if "`csv'" == "" {
        local f_book `"`out'.xlsx"'
        local ++ncheck
        local chk`ncheck' `"`f_book'"'
    }
    else {
        local f_items    `"`out'_items.csv"'
        local f_options  `"`out'_options.csv"'
        local f_coverage `"`out'_coverage.csv"'
        local f_summary  `"`out'_summary.csv"'
        local f_compare  `"`out'_compare.csv"'
        local ++ncheck
        local chk`ncheck' `"`f_items'"'
        foreach t in options coverage summary compare {
            if "`t'" == "coverage" local on "`study'"
            else if "`t'" == "compare" local on `"`compare'"'
            else local on "``t''"
            if `"`on'"' != "" {
                local ++ncheck
                local chk`ncheck' `"`f_`t''"'
            }
        }
    }
    * the crosswalk and the compare() file are never written to
    * (compared by name first; with replace, also a link to one of them)
    foreach how in same link {
      forvalues j = 1/`ncheck' {
        foreach f in using compare {
            local clash 0
            if "`how'" == "link" & "`replace'" == "" continue
            if `"``f''"' != "" mata: st_local("clash", strofreal(_cxc_`how'(st_local("chk`j'"), st_local("`f'"))))
            if `clash' {
                di as err `"output file `chk`j'' is also an input file; choose another out()"'
                exit 198
            }
        }
      }
    }
    if "`replace'" == "" {
        forvalues j = 1/`ncheck' {
            capture confirm new file `"`chk`j''"'
            if _rc & _rc != 602 {
                di as err `"cannot write output file `chk`j''; check the folder in out()"'
                exit _rc
            }
            if _rc {
                di as err `"output file `chk`j'' already exists; specify the replace option"'
                exit 602
            }
        }
    }

    * ---- everything below runs on a scratch copy; user data are untouched -----
    preserve

    if "`ext'" == ".csv" _cxc_qguard `"`using'"', varnames(1) `strictquotes'
    else quietly import excel `"`using'"', firstrow clear

    * mapped columns must exist in the imported file
    foreach o in wave concept wording options study {
        if "``o''" == "" continue
        capture confirm variable ``o''
        if _rc {
            quietly ds
            di as err "`o'(``o'') is not a column of the crosswalk file"
            di as err `"columns found: `r(varlist)'"'
            exit 111
        }
    }
    capture unab cxreserved : _cx*
    if !_rc {
        di as err "the crosswalk file has columns named _cx*, which cxchangelog reserves; rename them and rerun"
        exit 110
    }

    * standardize: _cxconcept _cxwkey _cxwnum _cxworder _cxword _cxopt _cxstudy
    local pass wave(`wave') concept(`concept') wording(`wording')
    if "`options'" != "" local pass `pass' options(`options')
    if "`study'"   != "" local pass `pass' study(`study')
    _cxc_prep, `pass' tag(the crosswalk file)
    local n_concepts = r(n_concepts)
    local n_waves    = r(n_waves)

    * column-safe names for the wave columns of the wide sheets
    forvalues i = 1/`n_waves' {
        mata: st_local("wlab`i'", st_global("_dta[_cxw`i']"))
        mata: st_local("cand", _cxc_wavename(st_local("wlab`i'")))
        local n 0
        local try "`cand'"
        while `: list try in wcols' {
            local ++n
            local try "`cand'_`i'"
            if `n' > 1 local try = usubstr("`cand'", 1, 24) + "_`i'_`n'"
        }
        local cand "`try'"
        local wname`i' "`cand'"
        local wcols `wcols' `cand'
    }

    tempfile base
    quietly save `"`base'"'

    * ---- wave-over-wave change counts (always computed; feeds r() results) -----
    * An item is "fielded" in a wave when its wording cell is nonblank.  The
    * wide-then-long reshape rectangularizes the concept-by-wave grid so that
    * added/removed/reworded can be read off consecutive waves.
    quietly {
        keep _cxconcept _cxworder _cxword
        reshape wide _cxword, i(_cxconcept) j(_cxworder)
        _cxc_fillw _cxword `n_waves'
        reshape long _cxword, i(_cxconcept) j(_cxworder)
        gen byte _cxpres = _cxword != ""
        sort _cxconcept _cxworder
        by _cxconcept: gen byte _cxadd = _cxpres == 1 & _n > 1 & _cxpres[_n - 1] == 0
        by _cxconcept: gen byte _cxrem = _cxpres == 0 & _n > 1 & _cxpres[_n - 1] == 1
        by _cxconcept: gen byte _cxrew = _cxpres == 1 & _n > 1 & _cxpres[_n - 1] == 1 ///
            & _cxword != _cxword[_n - 1]
        collapse (sum) fielded=_cxpres added=_cxadd removed=_cxrem reworded=_cxrew, ///
            by(_cxworder)
        summarize added, meanonly
        local n_added = r(sum)
        summarize removed, meanonly
        local n_removed = r(sum)
        summarize reworded, meanonly
        local n_changes = r(sum)
        mata: _cxc_wavevar()
        order wave fielded added removed reworded
        drop _cxworder
        tempfile fsum
        save `"`fsum'"'
    }

    * ---- diff against a prior crosswalk vintage ---------------------------------
    local n_diff 0
    if `"`compare'"' != "" {
        quietly {
            use `"`base'"', clear
            keep _cxconcept _cxwkey _cxwnum _cxword
            tempfile fcur
            save `"`fcur'"'
        }
        if "`pext'" == ".csv" _cxc_qguard `"`compare'"', varnames(1) `strictquotes'
        else quietly import excel `"`compare'"', firstrow clear
        foreach o in wave concept wording {
            capture confirm variable ``o''
            if _rc {
                di as err "`o'(``o'') is not a column of the compare() file; the prior vintage must use the same column names as the crosswalk"
                exit 111
            }
        }
        capture unab cxreserved : _cx*
        if !_rc {
            di as err "the compare() file has columns named _cx*, which cxchangelog reserves; rename them and rerun"
            exit 110
        }
        _cxc_prep, wave(`wave') concept(`concept') wording(`wording') tag(the compare() file)
        quietly {
            keep _cxconcept _cxwkey _cxword
            rename _cxword _cxpriorword
            tempfile fprior
            save `"`fprior'"'
            use `"`fcur'"', clear
            merge 1:1 _cxconcept _cxwkey using `"`fprior'"'
            gen status = cond(_merge == 1, "added",      ///
                cond(_merge == 2, "removed",             ///
                cond(_cxword != _cxpriorword, "reworded", "same")))
            drop if status == "same"
            local n_diff = _N
            sort _cxconcept _cxwkey
            drop _merge _cxwnum
            rename (_cxconcept _cxwkey _cxword _cxpriorword) ///
                   (concept wave current_wording prior_wording)
            order concept wave status prior_wording current_wording
            tempfile fdiff
            save `"`fdiff'"'
        }
    }

    * ---- items-by-wave sheet ------------------------------------------------------
    quietly {
        use `"`base'"', clear
        keep _cxconcept _cxworder _cxword _cxstudy
        local ivars _cxconcept
        if "`study'" != "" {
            bysort _cxconcept (_cxworder): replace _cxstudy = _cxstudy[1]
            local ivars _cxconcept _cxstudy
        }
        else drop _cxstudy
        reshape wide _cxword, i(`ivars') j(_cxworder)
        _cxc_fillw _cxword `n_waves'
        forvalues i = 1/`n_waves' {
            rename _cxword`i' `wname`i''
            mata: st_varlabel("`wname`i''", usubstr("wording in wave " + st_local("wlab`i'"), 1, 80))
        }
        rename _cxconcept concept
        if "`study'" != "" rename _cxstudy study
        sort concept
        if "`study'" != "" order concept study `wcols'
        else order concept `wcols'
        if "`csv'" == "" {
            export excel using `"`f_book'"', firstrow(variables) ///
                sheet("items_by_wave") replace
        }
        else export delimited using `"`f_items'"', quote replace
    }

    * ---- options-by-wave sheet -----------------------------------------------------
    if "`options'" != "" {
        quietly {
            use `"`base'"', clear
            keep _cxconcept _cxworder _cxopt
            reshape wide _cxopt, i(_cxconcept) j(_cxworder)
            _cxc_fillw _cxopt `n_waves'
            forvalues i = 1/`n_waves' {
                rename _cxopt`i' `wname`i''
                mata: st_varlabel("`wname`i''", usubstr("response options in wave " + st_local("wlab`i'"), 1, 80))
            }
            rename _cxconcept concept
            sort concept
            order concept `wcols'
            if "`csv'" == "" {
                export excel using `"`f_book'"', firstrow(variables) ///
                    sheet("options_by_wave") sheetreplace
            }
            else export delimited using `"`f_options'"', quote replace
        }
    }

    * ---- study coverage matrix ------------------------------------------------------
    if "`study'" != "" {
        quietly {
            use `"`base'"', clear
            gen byte _cxone = 1
            collapse (count) _cxone, by(_cxstudy _cxworder)
            reshape wide _cxone, i(_cxstudy) j(_cxworder)
            forvalues i = 1/`n_waves' {
                capture confirm variable _cxone`i', exact
                if _rc gen _cxone`i' = 0
                rename _cxone`i' `wname`i''
                replace `wname`i'' = 0 if missing(`wname`i'')
                mata: st_varlabel("`wname`i''", usubstr("items fielded in wave " + st_local("wlab`i'"), 1, 80))
            }
            rename _cxstudy study
            sort study
            order study `wcols'
            if "`csv'" == "" {
                export excel using `"`f_book'"', firstrow(variables) ///
                    sheet("study_coverage") sheetreplace
            }
            else export delimited using `"`f_coverage'"', quote replace
        }
    }

    * ---- header -----------------------------------------------------------------------
    di as txt _n "cxchangelog 0.1.6"
    di as txt "  crosswalk: " as res `"`using'"'
    di as txt "  concepts: " as res `n_concepts' as txt "    waves: " as res `n_waves'
    di as txt "  wave-over-wave: " as res `n_added' as txt " added, "  ///
        as res `n_removed' as txt " removed, " as res `n_changes' as txt " reworded"

    * ---- per-wave summary ----------------------------------------------------------------
    if "`summary'" != "" {
        quietly use `"`fsum'"', clear
        if "`csv'" == "" {
            quietly export excel using `"`f_book'"', firstrow(variables) ///
                sheet("wave_summary") sheetreplace
        }
        else quietly export delimited using `"`f_summary'"', quote replace
        di as txt _n "Per-wave changes relative to the previous wave (first wave is the baseline):"
        list wave fielded added removed reworded, noobs sep(0) abbreviate(12)
    }

    * ---- compare report ---------------------------------------------------------------------
    if `"`compare'"' != "" {
        quietly use `"`fdiff'"', clear
        if `n_diff' > 0 {
            if "`csv'" == "" {
                quietly export excel using `"`f_book'"', firstrow(variables) ///
                    sheet("compare") sheetreplace
            }
            else quietly export delimited using `"`f_compare'"', quote replace
        }
        di as txt _n "Differences vs " as res `"`compare'"' as txt ": " as res `n_diff'
        if `n_diff' > 0 list concept wave status, noobs sep(0) abbreviate(12)
        else {
            di as txt "  (no compare sheet written: the two vintages match)"
            if "`csv'" != "" {
                capture confirm file `"`f_compare'"'
                if !_rc di as txt `"  (`f_compare' is from an earlier run)"'
            }
        }
    }

    restore

    * ---- files written -------------------------------------------------------------------------
    if "`csv'" == "" di as txt _n "wrote " as res `"`f_book'"'
    else {
        di as txt _n "wrote " as res `"`f_items'"'
        if "`options'" != "" di as txt "wrote " as res `"`f_options'"'
        if "`study'"   != "" di as txt "wrote " as res `"`f_coverage'"'
        if "`summary'" != "" di as txt "wrote " as res `"`f_summary'"'
        if `"`compare'"' != "" & `n_diff' > 0 di as txt "wrote " as res `"`f_compare'"'
    }

    * ---- stored results ----------------------------------------------------------------------------
    return scalar n_concepts = `n_concepts'
    return scalar n_waves    = `n_waves'
    return scalar n_changes  = `n_changes'
    return scalar n_added    = `n_added'
    return scalar n_removed  = `n_removed'
    if `"`compare'"' != "" return scalar n_diff = `n_diff'
    return local outstub `"`out'"'
    if "`csv'" == "" return local outfile `"`f_book'"'
    else return local outfile `"`f_items'"'
end


* ---------------------------------------------------------------------------
* _cxc_qguard: import a delimited file under the stray-quote rule.  The same
* helper, with the same logic, ships in combineall, cxchangelog and
* convertanything (only the _cxc_ name prefix differs).
*   1. Import once with bindquote(strict) maxquotedrows(unlimited), so a
*      quoted field that spans lines stays one cell.
*   2. strictquotes: keep the strict result; no check, no fallback.
*   3. Fast path: if no string cell contains a line break, keep the strict
*      result.  The file is read once and nothing is printed.
*   4. Otherwise split each cell that contains a line break at its line
*      breaks.  A line after the first looks like a data row of this file
*      when it holds at least k-1 delimiters (k = number of columns of the
*      strict import).  When k <= 2 that is too weak, so the line must also
*      start with an id-like token (digits, optionally after up to four
*      letters and a _ or -, such as 17, Q12, id_003 or 2024-001) and the
*      file's first column must hold such values.
*      - Some line looks like a data row: an unmatched quote (such as the
*        inch mark in 5" screen) joined rows.  Warn, naming the file, the
*        row and column where the joined cell starts, and the strict and
*        loose row counts, then import again with the default loose binding
*        and keep that result.  This also holds when the file has genuine
*        multi-line fields as well: the stray-quote reading wins.
*      - No line does: the breaks are genuine multi-line text.  Keep the
*        strict result and print nothing.
* Leaves in the caller: qg_status (clean, multiline, stray or forced),
* qg_nread (imports run, 1 or 2), qg_nstrict, qg_nloose, qg_k, qg_obs and
* qg_var.  nowarn suppresses the warning (the caller prints its own).
* ---------------------------------------------------------------------------
program define _cxc_qguard
    version 16
    gettoken fname 0 : 0, parse(" ,")
    syntax , [STRICTQuotes NOWARN DELIMiters(string asis) *]
    local dl `delimiters'
    * valid UTF-8 is read as UTF-8; anything else with the default encoding
    local enc ""
    mata: _cxc_utf8(st_local("fname"))
    local options `"`options' stringcols(_all) `enc'"'
    if `"`delimiters'"' != "" local options `"`options' delimiters(`delimiters')"'
    c_local qg_status ""
    c_local qg_nloose ""
    c_local qg_obs ""
    c_local qg_var ""
    quietly import delimited using `"`macval(fname)'"', `options' ///
        bindquote(strict) maxquotedrows(unlimited) clear
    local nstrict = _N
    local k = c(k)
    c_local qg_nread 1
    c_local qg_nstrict `nstrict'
    c_local qg_k `k'
    if "`strictquotes'" != "" {
        c_local qg_status forced
        exit
    }
    mata: _cxc_qgscan(st_local("fname"), st_local("dl"))
    if "`qg_ml'" == "0" {
        c_local qg_status clean
        exit
    }
    if "`qg_hit'" == "0" {
        c_local qg_status multiline
        exit
    }
    quietly import delimited using `"`macval(fname)'"', `options' clear
    local nloose = _N
    c_local qg_status stray
    c_local qg_nread 2
    c_local qg_nloose `nloose'
    c_local qg_obs `qg_obs'
    c_local qg_var `qg_var'
    if "`nowarn'" == "" {
        di as err "warning:" as txt `" stray-quote check on file `fname'"'
        di as txt "  In the strict read, the quoted cell in row " as res `qg_obs' ///
            as txt ", column " as res "`qg_var'" as txt " runs on into lines"
        di as txt "  that look like data rows (each has at least " as res `k' - 1 ///
            as txt `" delimiter(s)): an unmatched quote, such as the inch mark in 5" screen, joined rows."'
        di as txt "  strict quote binding read " as res `nstrict' as txt ///
            " row(s); loose binding read " as res `nloose' as txt ///
            " row(s); using the loose result."
        di as txt "  If those lines are text inside one quoted field, " ///
            "specify {bf:strictquotes} to keep strict binding."
    }
end

mata:
// store the key of each wave 1..k in _dta[_cxw#].  Wave keys stay out of macro
// expansion, so a wave may be named Spring '22 or $5 trial
void _cxc_wavekeys(real scalar k)
{
    string colvector key
    real colvector   w
    real scalar      i

    key = st_sdata(., "_cxwkey")
    w   = st_data(., "_cxworder")
    for (i=1; i<=k; i++) st_global("_dta[_cxw" + strofreal(i) + "]", sort(select(key, w :== i), 1)[1])
}

// column name for a wave key.  strtoname() leaves a tab and a backtick as they
// are, so both become _ first
string scalar _cxc_wavename(string scalar key)
{
    string scalar s

    s = subinstr(subinstr("w" + key, char(9), "_"), char(96), "_")
    return(usubstr(strtoname(s), 1, 28))
}

// 1 when two names refer to one file: linked folders are followed, and letter
// case and the two ways to store an accented letter do not count
real scalar _cxc_same(string scalar a, string scalar b)
{
    return(ustrlower(ustrnormalize(_cxc_full(a), "nfc")) == ustrlower(ustrnormalize(_cxc_full(b), "nfc")))
}

// the full name of a file: linked folders in its path are followed
string scalar _cxc_full(string scalar f)
{
    string scalar p, d, b, w

    p = f
    if (p == "~" | substr(p, 1, 2) == "~/") {
        d = st_macroexpand(char(96) + ": environment HOME" + char(39))
        if (d != "") p = d + substr(p, 2, .)
    }
    w = pwd()
    pathsplit(pathresolve(w, p), d = "", b = "")
    // the last / matters: without it, _chdir() leaves out a .. at the end
    if (d != "") {
        if (_chdir(d + "/") == 0) d = pwd()
        (void) _chdir(w)
    }
    return(pathjoin(d, b))
}

// 1 when out is a link to the file in, or in is a link to out.  Two names with
// the same bytes are told apart by writing out again as a separate file, so
// that a later write to out cannot change in.
real scalar _cxc_link(string scalar out0, string scalar in0)
{
    real scalar   fh, gone
    string scalar s, out, in

    out = _cxc_full(out0)
    in = _cxc_full(in0)
    if (!fileexists(out) | !fileexists(in)) return(0)
    s = _cxc_bytes(out, .)
    if (s == "") return(0)
    if (s != _cxc_bytes(in, strlen(s))) return(0)
    if (_unlink(out)) return(0)
    gone = !fileexists(in)
    fh = fopen(out, "w")
    fwrite(fh, s)
    fclose(fh)
    return(gone)
}

// all bytes of a file; "" if its size is not want, or is over 1 GB
string scalar _cxc_bytes(string scalar f, real scalar want)
{
    real scalar   fh, n
    string scalar s

    fh = _fopen(f, "r")
    if (fh < 0) return("")
    fseek(fh, 0, 1)
    n = ftell(fh)
    fseek(fh, 0, -1)
    s = (n > 0 & n <= 1e9 & (want >= . | n == want) ? fread(fh, n) : "")
    fclose(fh)
    return(s)
}

// stop when the value of an option contains a character that Stata would expand
void _cxc_plain(string scalar opts)
{
    string rowvector o
    string scalar    s
    real scalar      i

    o = tokens(opts)
    for (i = 1; i <= cols(o); i++) {
        s = st_local(o[i])
        if (strpos(s, char(96)) | regexm(s, "[" + char(36) + "]([A-Za-z_]|" + char(123) + ")")) {
            errprintf("%s() may not contain a backtick or a dollar sign followed by a letter\n", o[i])
            exit(198)
        }
    }
}

// add the string variable wave: the wave key (local wlab#) of each row
void _cxc_wavevar()
{
    string colvector s
    real colvector   w
    real scalar      i

    w = st_data(., "_cxworder")
    s = J(rows(w), 1, "")
    for (i=1; i<=rows(w); i++) s[i] = st_local("wlab" + strofreal(w[i]))
    (void) st_addvar(max((1, max(strlen(s)))), "wave")
    st_sstore(., "wave", s)
}

// set local enc when the bytes of the file are valid UTF-8
void _cxc_utf8(string scalar fname)
{
    real scalar   fh
    string scalar s, chunk

    fh = _fopen(fname, "r")
    if (fh < 0) return
    s = ""
    while ((chunk = fread(fh, 1000000)) != J(0, 0, "")) s = s + chunk
    fclose(fh)
    if (ustrinvalidcnt(s) == 0) st_local("enc", `"encoding("utf-8")"')
}

// stray-quote rule (see _cxc_qguard): sets locals qg_ml (some string cell
// has a line break), qg_hit (some later line looks like a data row), and
// qg_obs/qg_var (the first such cell: lowest row, then leftmost column)
void _cxc_qgscan(string scalar fname, string scalar dl)
{
    real scalar k, j, i, r, anchor, bestr, bestj, found
    real vector ix
    string colvector s
    string scalar d

    st_local("qg_ml", "0")
    st_local("qg_hit", "0")
    // no rows (a header-only file): nothing to scan, and strpos() on an
    // empty column is a conformability error
    if (st_nobs() == 0) return
    k = st_nvar()
    bestr = bestj = .
    found = 0
    anchor = 1
    d = ","
    for (j = 1; j <= k; j++) {
        if (!st_isstrvar(j)) continue
        s = st_sdata(., j)
        ix = selectindex((strpos(s, char(10)) :+ strpos(s, char(13))) :> 0)
        if (length(ix) == 0) continue
        if (!found) {
            found = 1
            st_local("qg_ml", "1")
            d = _cxc_qgdelim(fname, dl, k)
            if (k <= 2) anchor = _cxc_qganchor()
        }
        if (!anchor) return
        for (i = 1; i <= length(ix); i++) {
            r = ix[i]
            if (r >= bestr) break
            if (_cxc_qgrowline(s[r], d, k)) {
                bestr = r
                bestj = j
                break
            }
        }
    }
    if (bestr < .) {
        st_local("qg_hit", "1")
        st_local("qg_obs", strofreal(bestr))
        st_local("qg_var", st_varname(bestj))
    }
}

// 1 if a line after the first line of cell c looks like a data row
real scalar _cxc_qgrowline(string scalar c, string scalar d, real scalar k)
{
    string scalar t, line
    real scalar p, first

    t = subinstr(c, char(13) + char(10), char(10))
    t = subinstr(t, char(13), char(10))
    first = 1
    while (1) {
        p = strpos(t, char(10))
        if (p) {
            line = substr(t, 1, p - 1)
            t = substr(t, p + 1, .)
        }
        else line = t
        if (!first) {
            if (_cxc_qgcount(line, d) >= k - 1) {
                if (k > 2) return(1)
                if (_cxc_qgidlike(_cxc_qglead(line, d, k))) return(1)
            }
        }
        first = 0
        if (!p) return(0)
    }
    return(0)
}

// the delimiter: delimiters() when given, else the candidate (comma, tab,
// semicolon, pipe) that splits the first line of the file into k fields,
// else the most frequent candidate on that line, else comma
string scalar _cxc_qgdelim(string scalar fname, string scalar dl, real scalar k)
{
    real scalar fh, j, n, best, bestn, p
    string scalar buf
    string rowvector cand

    if (dl == char(92) + "t") return(char(9))
    if (dl != "") return(dl)
    cand = (",", char(9), ";", "|")
    fh = _fopen(fname, "r")
    if (fh < 0) return(",")
    buf = fread(fh, 65536)
    fclose(fh)
    if (buf == J(0, 0, "")) return(",")
    if (substr(buf, 1, 3) == char(239) + char(187) + char(191)) buf = substr(buf, 4, .)
    p = strpos(buf, char(10))
    if (p) buf = substr(buf, 1, p - 1)
    p = strpos(buf, char(13))
    if (p) buf = substr(buf, 1, p - 1)
    best = 1
    bestn = 0
    for (j = 1; j <= cols(cand); j++) {
        n = _cxc_qgcount(buf, cand[j])
        if (k > 1 & n == k - 1) return(cand[j])
        if (n > bestn) {
            best = j
            bestn = n
        }
    }
    return(cand[best])
}

// number of delimiter characters in s (each character of d counts)
real scalar _cxc_qgcount(string scalar s, string scalar d)
{
    real scalar j, n
    n = 0
    for (j = 1; j <= strlen(d); j++) {
        n = n + strlen(s) - strlen(subinstr(s, substr(d, j, 1), ""))
    }
    return(n)
}

// the first field of a line (the whole line when k == 1)
string scalar _cxc_qglead(string scalar line, string scalar d, real scalar k)
{
    real scalar j, p, q
    if (k == 1) return(line)
    p = strlen(line) + 1
    for (j = 1; j <= strlen(d); j++) {
        q = strpos(line, substr(d, j, 1))
        if (q & q < p) p = q
    }
    return(substr(line, 1, p - 1))
}

// 1 if s is an id-like token: 17, Q12, id_003, 2024-001 (quotes allowed)
real scalar _cxc_qgidlike(string scalar s)
{
    string scalar t
    t = strtrim(s)
    if (strlen(t) >= 2 & substr(t, 1, 1) == char(34) & substr(t, -1, 1) == char(34)) {
        t = substr(t, 2, strlen(t) - 2)
    }
    return(ustrregexm(t, "^[A-Za-z]{0,4}[_-]?[0-9]+([._-][0-9]+)*$"))
}

// 1 if the first column holds id-like values (the file's row pattern,
// needed when k <= 2): any nonmissing number, or any string whose first
// line is id-like
real scalar _cxc_qganchor()
{
    real scalar i, p
    string colvector s
    string scalar t
    if (!st_isstrvar(1)) return(missing(st_data(., 1)) < st_nobs())
    s = st_sdata(., 1)
    for (i = 1; i <= rows(s); i++) {
        t = subinstr(s[i], char(13), char(10))
        p = strpos(t, char(10))
        if (p) t = substr(t, 1, p - 1)
        if (_cxc_qgidlike(t)) return(1)
    }
    return(0)
}
end

* ---------------------------------------------------------------------------
* _cxc_fillw stub k: after reshape wide, add an empty string column stub#
* for each wave 1..k that no fielded row reached (a wave whose wordings are
* all blank), so every wave keeps its column
* ---------------------------------------------------------------------------
program define _cxc_fillw
    version 16.0
    args stub k
    forvalues i = 1/`k' {
        capture confirm variable `stub'`i', exact
        if _rc quietly gen str1 `stub'`i' = ""
    }
end

* ---------------------------------------------------------------------------
* _cxc_prep: standardize an imported crosswalk into _cx* working variables.
* Leaves one row per fielded concept-wave, with:
*   _cxconcept  concept id (trimmed string)
*   _cxwkey     wave value as a string key
*   _cxwnum     numeric wave sort value (real value, or alphabetical rank)
*   _cxworder   dense wave rank 1..k
*   _cxword     question wording (trimmed string; nonblank)
*   _cxopt      response options ("" when options() not given)
*   _cxstudy    study/module tag ("" when study() not given)
* Returns r(n_concepts) and r(n_waves), and leaves the wave keys, in order, in
* the characteristics _dta[_cxw1], _dta[_cxw2], ...
* ---------------------------------------------------------------------------
program define _cxc_prep, rclass
    version 16.0
    syntax , WAVE(name) CONCEPT(name) WORDING(name) ///
        [ OPTIONS(name) STUDY(name) TAG(string) ]

    * concept and wording as trimmed strings
    capture confirm string variable `concept'
    if _rc {
        quietly gen _cxconcept = strtrim(strofreal(`concept', "%18.0g"))
        quietly replace _cxconcept = "" if missing(`concept')
    }
    else quietly gen _cxconcept = strtrim(`concept')

    capture confirm string variable `wording'
    if _rc {
        quietly gen _cxword = strtrim(strofreal(`wording', "%18.0g"))
        quietly replace _cxword = "" if missing(`wording')
    }
    else quietly gen _cxword = strtrim(`wording')

    * wave key and ordering: numeric order when wave values are numbers,
    * alphabetical order otherwise
    capture confirm string variable `wave'
    if _rc {
        quietly gen _cxwkey = strtrim(strofreal(`wave', "%18.0g"))
        quietly replace _cxwkey = "" if missing(`wave')
        quietly gen double _cxwnum = `wave'
    }
    else {
        quietly gen _cxwkey = strtrim(`wave')
        quietly gen double _cxwnum = real(_cxwkey)
        capture assert !missing(_cxwnum) if _cxwkey != ""
        if _rc {
            drop _cxwnum
            quietly egen double _cxwnum = group(_cxwkey)
        }
    }

    * options / study, when mapped
    if "`options'" != "" {
        capture confirm string variable `options'
        if _rc {
            quietly gen _cxopt = strtrim(strofreal(`options', "%18.0g"))
            quietly replace _cxopt = "" if missing(`options')
        }
        else quietly gen _cxopt = strtrim(`options')
    }
    else quietly gen _cxopt = ""
    if "`study'" != "" {
        capture confirm string variable `study'
        if _rc {
            quietly gen _cxstudy = strtrim(strofreal(`study', "%18.0g"))
            quietly replace _cxstudy = "" if missing(`study')
        }
        else quietly gen _cxstudy = strtrim(`study')
    }
    else quietly gen _cxstudy = ""

    * the wave list comes from every row with a concept and a wave, so a wave
    * in which every wording is blank (nothing fielded) is still a wave
    quietly drop if _cxconcept == "" | _cxwkey == ""
    if _N == 0 {
        di as err "no usable rows in `tag': every row lacks a concept, a wave, or a wording"
        exit 2000
    }
    sort _cxwnum _cxconcept
    quietly egen int _cxworder = group(_cxwnum)
    quietly summarize _cxworder, meanonly
    local k = r(max)
    mata: _cxc_wavekeys(`k')

    * usable rows: a fielded item has a concept, a wave, and a nonblank wording
    quietly drop if _cxword == ""
    if _N == 0 {
        di as err "no usable rows in `tag': every row lacks a concept, a wave, or a wording"
        exit 2000
    }

    * one row per concept per wave
    capture isid _cxconcept _cxworder
    if _rc {
        di as err "`tag' has more than one row for the same concept and wave; keep one row per concept per wave"
        exit 459
    }

    sort _cxwnum _cxconcept
    keep _cxconcept _cxwkey _cxwnum _cxworder _cxword _cxopt _cxstudy

    * results
    tempvar tg
    quietly egen byte `tg' = tag(_cxconcept)
    quietly count if `tg'
    return scalar n_concepts = r(N)
    return scalar n_waves = `k'
end
