# -*- coding: utf-8 -*-
"""
Multiple VANILLA IRS pricing from a two-tab population workbook, reconciled
against the RiskWatch FRTB SA report.

Reads one Excel workbook with a TRANSPOSED layout (field label per row in
column A, one deal per column), the two legs matched on DealNum:
  * a 'Fixed' tab (Swap Fixed Leg)
  * a 'Float' tab (Swap Pre-determined Leg)

Scope (current):
  * vanilla swaps only -- the Variable Notional field carries a single constant
    notional; multi-step (amortizing) notional schedules are skipped

Pricing is delegated entirely to swapPricing.Swap; this module reads the tabs,
applies the scope filter, matches the legs, translates each pair into the
params dict Swap understands, and (optionally) compares our MtM to the
'Mark to Market' column of the FRTB SA report (frtb_sa_report.csv), where
swaps appear in 'Instrument ID' as "IRS <DealNum>".

Targets Python 2.7 (no f-strings, explicit float division, object base).

@author: E42656
"""

import re
from collections import OrderedDict

import pandas as pd

from preDeterminedSwapPricing import Swap

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 200)

INPUT_XLSX = 'Pre-Determined_Swaps_Population_Input.xlsx'
FIXED_SHEET = 'Fixed'
FLOAT_SHEET = 'Float'
VALUATION_DATE = '2025-12-31'

# RiskWatch FRTB SA report (set to None to skip the MtM comparison).
RW_MTM_CSV = None
RW_INSTRUMENT_COL = 'Instrument ID'
RW_MTM_COL = 'Mark to Market'


# Fixed-leg Coupon Rate is quoted in PERCENT (e.g. 2.58 -> 0.0258).
RATE_IS_PERCENT = True

# Float-leg Last Reset Rate is already a DECIMAL (e.g. 0.02083); no /100.
RESET_IS_PERCENT = False

# Float-leg spread is quoted as a DECIMAL too (e.g. 0.001 = 10bp); no /100.
SPREAD_IS_PERCENT = False

# Pay/receive direction is NOT carried in the population workbook. Deals with
# no explicit direction field fall back to this ('pay' = pay fixed / payer).
DEFAULT_POSITION = 'pay'

# Map a workbook curve-index name to the curve-tab / RiskWatch risk-factor name
# (e.g. the 6M-tagged 'EUR-SWP-6M-ERX' -> 'EUR-SWP-ERX'). Unmapped names pass
# through unchanged. Set in main.py; the pricing engine is not touched.
CURVE_ALIASES = {}

# Optional reset-rate override file (set to None to skip). Two columns:
#   deal id | last reset rate
# When supplied, it supersedes the Float tab's Last Reset Rate for that deal.
# Rate units follow RATE_IS_PERCENT. The Real Start Date is an input on the
# Float tab and is never overridden.
RESET_CSV = None

# Strings that mean "no value" (blank cells, Excel error tokens).
_NA_TOKENS = ('', 'nan', 'none', 'na', 'n/a', '#value!', '#n/a', '#ref!',
              '#div/0!', '#name?', '#num!', '#null!')


def _u(v):
    '''Coerce a CSV header or cell to unicode without tripping Python 2.7's
    implicit ASCII decode. Under 2.7 pandas hands back CSV text as bytes, so a
    non-ASCII byte inside u'{0}'.format(v) would raise UnicodeDecodeError.
    utf-8 first, latin-1 as a never-fail fallback.'''
    if isinstance(v, bytes):
        try:
            return v.decode('utf-8')
        except UnicodeDecodeError:
            return v.decode('latin-1')
    return u'{0}'.format(v)


def _norm_header(col):
    return re.sub(r'[^a-z0-9]', '', _u(col).lower())


def _norm_id(v):
    s = u'{0}'.format(v).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s


def _parse_adjustment(value, default=True):
    '''Per-leg calendar-adjustment cell -> bool.

    True  : true/t/1/yes/y/adjusted/adj/following/roll
    False : false/f/0/no/n/unadjusted/unadj/schedule
    blank / NaN / unknown -> `default` (the book-level fallback).
    '''
    s = _u(value).strip().lower()
    if s in _NA_TOKENS:
        return default
    if s in ('true', 't', '1', 'yes', 'y', 'adjusted', 'adj', 'following', 'roll'):
        return True
    if s in ('false', 'f', '0', 'no', 'n', 'unadjusted', 'unadj', 'schedule'):
        return False
    return default


def _resolve_col(df, wanted):
    '''Find a column by normalised name (tolerant of case / trailing spaces).'''
    target = _norm_header(wanted)
    for c in df.columns:
        if _norm_header(c) == target:
            return c
    return None


# Field parsers
def _clean_num(x):
    '''Parse a numeric cell; blanks / Excel error tokens -> None.'''
    s = u'{0}'.format(x).replace('%', '').replace(',', '.').strip()
    if s.lower() in _NA_TOKENS:
        return None
    return float(s)


def to_rate(x, rate_is_percent=RATE_IS_PERCENT):
    '''Percent (or decimal) string -> decimal rate. Missing -> 0.0.'''
    v = _clean_num(x)
    if v is None:
        return 0.0
    return v / 100.0 if rate_is_percent else v


def to_reset_rate(x, rate_is_percent=RATE_IS_PERCENT):
    v = _clean_num(x)
    if v is None:
        return float('nan')
    return v / 100.0 if rate_is_percent else v


def to_spread(x, spread_is_percent=SPREAD_IS_PERCENT):
    '''Float-leg spread cell -> decimal. Missing / blank -> 0.0.'''
    v = _clean_num(x)
    if v is None:
        return 0.0
    return v / 100.0 if spread_is_percent else v


def term_to_years(term):
    '''"6-Months"/"12-Months"/"6M" -> 0.5 / 1.0 / 0.5 (years), for Swap.'''
    digits = re.findall(r'\d+', u'{0}'.format(term))
    if not digits:
        raise ValueError('Cannot read a term from {0!r}'.format(term))
    return int(digits[0]) / 12.0


def parse_schedule(raw):
    '''
    "{2051/01/02 32000000|...}" -> [(Timestamp, notional), ...] sorted by date.
    A vanilla swap has exactly one entry: (maturity, constant notional).
    '''
    s = u'{0}'.format(raw).strip().strip('{}').strip()
    pairs = []
    for chunk in s.split('|'):
        chunk = chunk.strip()
        if not chunk:
            continue
        parts = chunk.split()
        date = pd.Timestamp(parts[0])              # YYYY/MM/DD is unambiguous
        notional = float(parts[1]) if len(parts) > 1 else 0.0
        pairs.append((date, notional))
    pairs.sort(key=lambda p: p[0])
    if not pairs:
        raise ValueError('Empty notional schedule: {0!r}'.format(raw))
    return pairs


# ---------------------------------------------------------------------------
# Two-tab population workbook reader (transposed: field per row, deal per col)
# ---------------------------------------------------------------------------
_SHEET_CANON = {
    'name':                 'name',
    'type':                 'leg_type',
    'theovalue':            'theo_value',
    'realstartdate':        'real_start_date',
    'discountcurve':        'discount_curve',
    'currency':             'currency',
    'variablenotional':     'notional_field',
    'term':                 'term',
    'underlyingcurveindex': 'curve_index',
    'lastresetrate':        'last_reset_rate',
    'nextresetrate':        'next_reset_rate',
    'couponrate':           'coupon_rate',
    'daycountbasis':        'day_count_basis',
    'maturitydate':         'maturity_date',
    'calendaradjustment':   'calendar_adjustment',
    'businessdayrule':      'business_day_rule',
    # float-leg spread over the index (optional column); absent -> 0.0
    'spread':               'float_spread',
    'floatspread':          'float_spread',
    'basisspread':          'float_spread',
    # pay/receive, if the workbook is ever extended to carry it
    'payreceiveindicator':  'pay_receive',
    'payreceive':           'pay_receive',
    'position':             'pay_receive',
    'direction':            'pay_receive',
}


def _deal_num_from_name(name):
    '''"Float Leg of P1228524" / "P1228524" -> "P1228524".'''
    s = _u(name).strip()
    idx = s.lower().rfind('leg of ')
    if idx != -1:
        s = s[idx + len('leg of '):].strip()
    return _norm_id(s)


def _read_swap_sheet(path, sheet):
    '''
    Read one transposed leg tab into a list of per-deal dict records keyed by
    canonical field names. Column A holds the field labels; each further column
    is one deal. The top index row and any column without a Name are ignored.
    '''
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    if raw.shape[1] < 2:
        return []

    keys = []
    for lab in raw.iloc[:, 0]:
        if lab is None or (isinstance(lab, float) and pd.isna(lab)):
            keys.append(None)
        else:
            keys.append(_SHEET_CANON.get(_norm_header(lab)))

    records = []
    for j in range(1, raw.shape[1]):
        rec = {}
        for i, key in enumerate(keys):
            if key is not None:
                rec[key] = raw.iat[i, j]
        name = rec.get('name')
        if name is None or _u(name).strip().lower() in _NA_TOKENS:
            continue                       # empty trailing column
        rec['deal_num'] = _deal_num_from_name(name)
        records.append(rec)
    return records


def notional_from_field(raw):
    '''
    'Variable Notional' -> (notional, n_entries). A plain number is a single
    entry; a brace/pipe schedule string (amortizing) reports its entry count so
    the vanilla filter can skip multi-step notionals.
    '''
    s = _u(raw).strip()
    try:
        return float(s.replace(',', '')), 1
    except (ValueError, TypeError):
        sched = parse_schedule(s)
        return sched[0][1], len(sched)


def load_rw_swap_mtm(path, instrument_col=RW_INSTRUMENT_COL, mtm_col=RW_MTM_COL):
    '''
    {DealNum -> Mark to Market} from the FRTB SA report.

    Swap rows carry Instrument ID like "IRS '100002'" / "IRS 100002"; the
    leading IRS tag (and any quotes) are stripped to recover the DealNum.
    Non-IRS rows (bonds etc.) are ignored.
    '''
    df = pd.read_csv(path, dtype=str)
    inst_c = _resolve_col(df, instrument_col)
    mtm_c = _resolve_col(df, mtm_col)
    if inst_c is None or mtm_c is None:
        raise KeyError(
            'FRTB report missing columns {0!r}/{1!r}. Found: {2}'.format(
                instrument_col, mtm_col, list(df.columns)))

    out = {}
    for _, r in df.iterrows():
        inst = u'{0}'.format(r[inst_c]).strip()
        if not inst.upper().startswith('IRS'):
            continue
        deal = _norm_id(inst[3:].strip().strip('\'"').strip())
        mtm = _clean_num(r[mtm_c])
        if deal and mtm is not None:
            out[deal] = mtm
    return out


# Reset-rate override file: {DealNum -> last_reset_rate}. The Real Start Date
# is an input on the Float tab of the population workbook and is NOT
# overridable here.
_RESET_ID_ALIASES = ('dealnum', 'dealnumber', 'dealid', 'swapid', 'swapnum',
                     'id', 'instrumentid')
_RESET_RATE_ALIASES = ('lastresetrate', 'resetrate')


def _resolve_any(df, aliases):
    '''First column whose normalised header matches one of `aliases`.'''
    for c in df.columns:
        if _norm_header(c) in aliases:
            return c
    return None


def load_reset_rates(path, rate_is_percent=RATE_IS_PERCENT):
    '''
    Read the reset-rate override file into {DealNum -> last_reset_rate}.

    Two columns are expected (case / punctuation tolerant): a deal id and a
    last reset rate. Rate units follow rate_is_percent. Rows without a usable
    deal id or rate are skipped. The Real Start Date is an input on the
    Float tab of the population workbook and cannot be overridden here.
    '''
    df = pd.read_csv(path, dtype=str)
    id_c = _resolve_any(df, _RESET_ID_ALIASES)
    rate_c = _resolve_any(df, _RESET_RATE_ALIASES)
    if id_c is None or rate_c is None:
        raise KeyError(
            'Reset file {0!r} needs a deal-id and a reset-rate column. '
            'Found: {1}'.format(path, [_u(c) for c in df.columns]))

    out = {}
    for _, r in df.iterrows():
        deal = _norm_id(r[id_c])
        if deal.lower() in _NA_TOKENS:
            continue
        v = to_reset_rate(r[rate_c], rate_is_percent)
        if not pd.isna(v):
            out[deal] = float(v)
    return out


# Portfolio: load -> filter to vanilla -> match on DealNum -> price via Swap
class SwapPortfolio(object):
 
    def __init__(self, curves, input_xlsx=INPUT_XLSX, fixed_sheet=FIXED_SHEET,
                 float_sheet=FLOAT_SHEET, valuation_date=VALUATION_DATE,
                 rate_is_percent=RATE_IS_PERCENT, reset_is_percent=RESET_IS_PERCENT,
                 rw_mtm_csv=RW_MTM_CSV, rw_instrument_col=RW_INSTRUMENT_COL,
                 rw_mtm_col=RW_MTM_COL, only_ids=None, reset_csv=RESET_CSV,
                 default_position=DEFAULT_POSITION, curve_aliases=CURVE_ALIASES,
                 spread_is_percent=SPREAD_IS_PERCENT, fx=None):
        self.curves = curves
        self.input_xlsx = input_xlsx
        self.fixed_sheet = fixed_sheet
        self.float_sheet = float_sheet
        self.valuation_date = valuation_date
        # fixed coupon is quoted in percent; the float last reset rate is a
        # decimal -- carried as two independent unit flags.
        self.rate_is_percent = rate_is_percent
        self.reset_is_percent = reset_is_percent
        # float-leg spread units + the EUR FX converter (None -> no conversion)
        self.spread_is_percent = spread_is_percent
        self.fx = fx
        # pay/receive is absent from the workbook; deals with no explicit
        # direction fall back to this and are reported once in price().
        self.default_position = default_position
        self._defaulted_position = []
        # workbook curve-index name -> curve-tab / RiskWatch name
        self.curve_aliases = dict(curve_aliases) if curve_aliases else {}

        # optional reset-rate override file, loaded once
        #   {deal_num -> last_reset_rate}
        self.reset_csv = reset_csv
        self.reset_lookup = (load_reset_rates(reset_csv, rate_is_percent)
                             if reset_csv else {})
 
        self.rw_mtm_csv = rw_mtm_csv
        self.rw_instrument_col = rw_instrument_col
        self.rw_mtm_col = rw_mtm_col
 
        # optional troubleshooting filter: restrict the book to these DealNums
        self.only_ids = (set(_norm_id(i) for i in only_ids)
                         if only_ids else None)
 
        self.swaps = OrderedDict()        # deal_num -> swapPricing.Swap
        self.skipped = []                 # (deal_num, reason)
        self.rw_mtm = {}                  # deal_num -> RiskWatch MtM
        self.results = None               # DataFrame, set by price()
 
    # -- scope filter --------------------------------------------------------
    @staticmethod
    def _is_vanilla(row):
        '''Vanilla = a single (constant) notional. The population workbook has
        no notional-at-start/end flags, so only the schedule arity is checked.'''
        try:
            return notional_from_field(row.get('notional_field'))[1] == 1
        except Exception:
            return False

    def _alias_curve(self, name):
        '''Resolve a workbook curve-index name to a curve-tab name.

        An explicit curve_aliases entry wins. Otherwise a '6 months' index name
        (carrying a '-6M' tenor tag) is not bootstrapped separately, so the
        '-6M' tag is REMOVED and any variant suffix is preserved:
        'EUR-SWP-6M-ERX' -> 'EUR-SWP-ERX', 'EUR-SWP-6M' -> 'EUR-SWP'. All
        other names, including the discount curves, pass through unchanged.'''
        key = _u(name).strip()
        if key in self.curve_aliases:
            return self.curve_aliases[key]
        return key.replace('-6M', '')

    def _resolve_position(self, fx, deal_num):
        '''Pay/receive direction. The population workbook does not carry it, so
        an explicit field is honoured if one is ever added; otherwise the deal
        falls back to self.default_position and is recorded for one warning.'''
        s = _u(fx.get('pay_receive')).strip().upper()
        if s.startswith('P'):
            return 'pay'
        if s.startswith('R'):
            return 'receive'
        self._defaulted_position.append(deal_num)
        return self.default_position
 
    # -- inputs --------------------------------------------------------------
    def load_pairs(self):
        '''[(fixed_rec, float_rec), ...] for vanilla deals matched on DealNum.'''
        fixed = _read_swap_sheet(self.input_xlsx, self.fixed_sheet)
        floating = _read_swap_sheet(self.input_xlsx, self.float_sheet)
 
        float_by_num = {}
        for r in floating:
            float_by_num[r['deal_num']] = r
 
        pairs = []
        self.skipped = []
        for fx in fixed:
            num = fx['deal_num']
            if self.only_ids is not None and num not in self.only_ids:
                continue                          # outside the troubleshooting scope
            if not self._is_vanilla(fx):
                self.skipped.append((num, 'fixed leg not vanilla (multi-step notional)'))
                continue
            fl = float_by_num.get(num)
            if fl is None:
                self.skipped.append((num, 'no matching float leg'))
            elif not self._is_vanilla(fl):
                self.skipped.append((num, 'float leg not vanilla (multi-step notional)'))
            else:
                pairs.append((fx, fl))
        return pairs
 
    def _build_params(self, fx, fl):
        '''Translate a matched fixed/float pair into a swapPricing.Swap dict.'''
        notional = notional_from_field(fx.get('notional_field'))[0]
        maturity = pd.to_datetime(fx['maturity_date'])
 
        # pay/receive is not in the population workbook (see _resolve_position)
        position = self._resolve_position(fx, fx['deal_num'])
 
        deal_num = fx['deal_num']
        deal_id = deal_num

        # Day-count basis: the fixed tab has a 'Day Count Basis'; on the float
        # tab the basis sits in the (mislabelled) 'Coupon Rate' field.
        fixed_basis = _u(fx.get('day_count_basis', '')).strip()
        float_basis = _u(fl.get('day_count_basis') or fl.get('coupon_rate') or '').strip()

        # Each leg carries its own 'Real Start Date' -- the START of the first
        # (live) accrual period. Schedules are generated FORWARD from it, so
        # the two legs of a deal need not share a start date.
        fixed_start = pd.to_datetime(fx['real_start_date'])
        float_start = pd.to_datetime(fl['real_start_date'])

        # Float first-period reset (decimal), read from the Float tab. The
        # optional override file (rate only) can supersede it.
        last_reset_rate = to_reset_rate(fl.get('last_reset_rate'),
                                        self.reset_is_percent)
        if deal_num in self.reset_lookup:
            last_reset_rate = self.reset_lookup[deal_num]
 
        return {
            # identification / reporting
            'id':                deal_id,
            'deal_num':          deal_num,
            'instrument_type':   _u(fx.get('leg_type', 'Vanilla IRS')).strip() or 'Vanilla IRS',
            'currency':          u'{0}'.format(fx.get('currency', '')).strip(),
 
            # pricing inputs consumed by swapPricing.Swap
            'valuation_date':    self.valuation_date,
            'notional':          notional,
            'position':          position,
            # per-leg calendar adjustment read from each leg's CSV column
            'fixed_calendar_adjustment': _parse_adjustment(fx.get('calendar_adjustment')),
            'float_calendar_adjustment': _parse_adjustment(fl.get('calendar_adjustment')),
            # per-leg 'Business Day Rule' ("Modified Following 0-day (CalEUR)"):
            # roll convention, x-day offset and holiday calendar. Parsed in
            # preDeterminedSwapPricing.parse_business_day_rule.
            'fixed_business_day_rule': _u(fx.get('business_day_rule', '')).strip(),
            'float_business_day_rule': _u(fl.get('business_day_rule', '')).strip(),
            'fixed_real_start_date': fixed_start,
            'float_real_start_date': float_start,
            'maturity_date':     maturity,
            'fixed_rate':        to_rate(fx.get('coupon_rate'), self.rate_is_percent),
            'fixed_term_years':  term_to_years(fx['term']),
            'fixed_basis':       fixed_basis,
            'float_term_years':  term_to_years(fl['term']),
            'float_basis':       float_basis,
            'float_index':       u'{0}'.format(fl.get('curve_index', '')).strip(),
            'last_reset_rate':   last_reset_rate,
            'float_spread':      to_spread(fl.get('float_spread'),
                                           self.spread_is_percent),
            'discount_curve':    self._alias_curve(fx.get('discount_curve', '')),
            'forecast_curve':    self._alias_curve(fl.get('curve_index', '')),
        }
 
    # -- pricing -------------------------------------------------------------
    def price(self):
        '''Price every vanilla swap via swapPricing.Swap; return the summary.'''
        pairs = self.load_pairs()
        self._defaulted_position = []
 
        self.rw_mtm = {}
        if self.rw_mtm_csv:
            self.rw_mtm = load_rw_swap_mtm(self.rw_mtm_csv,
                                           self.rw_instrument_col,
                                           self.rw_mtm_col)
        compare = bool(self.rw_mtm_csv)
 
        self.swaps = OrderedDict()
        rows = []
        available = set(self.curves.curves.keys())
        for fx, fl in pairs:
            params = self._build_params(fx, fl)
 
            # skip cleanly when the deal cannot/should not be priced here
            missing = [c for c in (params['discount_curve'], params['forecast_curve'])
                       if c not in available]
            if missing:
                self.skipped.append((params['deal_num'],
                                     'curve(s) not loaded: {0}'.format(missing)))
                continue
 
            try:
                swap = Swap(self.curves, params)
                self.swaps[params['deal_num']] = swap
                fixed_pv, float_pv, mtm, err = (swap.fixed_leg_pv(),
                                                swap.float_leg_pv(),
                                                swap.npv(), '')
            except Exception as e:
                fixed_pv = float_pv = mtm = float('nan')
                err = str(e)
 
            # Restate the priced leg PVs and MtM from the deal's own currency
            # into the EUR reporting currency (RiskWatch reports in reporting
            # currency). No FX converter -> factor 1.0, so a EUR book is
            # unchanged.
            fx_factor = (self.fx.factor(params['currency'])
                         if self.fx is not None else 1.0)
            fixed_pv = fixed_pv * fx_factor
            float_pv = float_pv * fx_factor
            mtm = mtm * fx_factor
 
            row = OrderedDict([
                ('DealNum',      params['deal_num']),
                ('ID',           params['id']),
                ('Swap type',    params['instrument_type']),
                ('Currency',     params['currency']),
                ('Position',     'PAY fixed' if params['position'] == 'pay'
                                 else 'RECEIVE fixed'),
                ('Notional',     params['notional']),
                ('Fixed Leg PV', round(fixed_pv, 2)),
                ('Float Leg PV', round(float_pv, 2)),
            ])
 
            if compare:
                rw = self.rw_mtm.get(params['deal_num'], float('nan'))
                if pd.notna(mtm) and pd.notna(rw) and rw != 0:
                    pct = (mtm / rw - 1.0) * 100.0
                else:
                    pct = float('nan')
                row['MtM-UAT'] = round(mtm, 2)
                row['MtM-RiskWatch'] = round(rw, 2) if pd.notna(rw) else float('nan')
                row['(MtM-UAT/RW-1)%'] = round(pct, 4) if pd.notna(pct) else float('nan')
            else:
                row['MtM'] = round(mtm, 2)
 
            row['Error'] = err
            rows.append(row)
 
        out = pd.DataFrame(rows)
        if 'Error' in out.columns and (out['Error'] == '').all():
            out = out.drop(columns=['Error'])
        self.results = out
 
        if self.skipped:
            from collections import Counter
            reasons = Counter(r for _, r in self.skipped)
            print('Skipped {0} deal(s):'.format(len(self.skipped)))
            for reason, n in reasons.most_common():
                print('  {0:>4d}  {1}'.format(n, reason))

        if self._defaulted_position:
            deals = sorted(set(self._defaulted_position))
            print('WARNING: pay/receive not in workbook -- defaulted {0} deal(s) '
                  'to {1!r}: {2}'.format(len(deals), self.default_position, deals))
 
        return out
 
    def summary(self):
        '''The per-swap results DataFrame (prices on first call if needed).'''
        if self.results is None:
            self.price()
        return self.results