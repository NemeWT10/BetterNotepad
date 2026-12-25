namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    // ---- annuities (money paid out is negative) ----

    private static double Growth(double rate, double periods) => Math.Pow(1 + rate, periods);

    private static double Payment(double rate, double n, double pv, double fv, bool atStart)
    {
        Need(n != 0 && rate > -1);
        if (rate == 0) return -(pv + fv) / n;
        var g = Growth(rate, n);
        // So many periods that nothing is ever paid back.
        if (double.IsInfinity(g)) return -rate * pv / (atStart ? 1 + rate : 1);
        return -rate * (fv + pv * g) / ((g - 1) * (atStart ? 1 + rate : 1));
    }

    private static double FutureValue(double rate, double n, double payment, double pv, bool atStart)
    {
        if (rate == 0) return -(pv + payment * n);
        var g = Growth(rate, n);
        return -(pv * g + payment * (atStart ? 1 + rate : 1) * (g - 1) / rate);
    }

    private static double InterestPart(double rate, double period, double n, double pv, double fv, bool atStart)
    {
        Need(period >= 1 && period < n + 1);
        if (atStart && period == 1) return 0;
        var payment = Payment(rate, n, pv, fv, atStart);
        var interest = FutureValue(rate, period - 1, payment, pv, atStart) * rate;
        return atStart ? interest / (1 + rate) : interest;
    }

    private static Operand Cumulative(Evaluator ev, Operand[] a, bool interest)
    {
        double rate = ev.Num(a, 0), n = ev.Num(a, 1), pv = ev.Num(a, 2), from = Math.Ceiling(ev.Num(a, 3)), to = Math.Floor(ev.Num(a, 4)), type = ev.Num(a, 5);
        Need(rate > 0 && n > 0 && pv > 0 && from >= 1 && to >= from && to <= n && type is 0 or 1 && to - from < 100000);
        var payment = Payment(rate, n, pv, 0, type == 1);
        double total = 0;
        for (var p = from; p <= to; p++)
        {
            var part = InterestPart(rate, p, n, pv, 0, type == 1);
            total += interest ? part : payment - part;
        }
        return total;
    }

    /// <summary>A root of f near a guess: Newton's method, falling back to bracketing.</summary>
    private static double Root(Func<double, double> f, double guess, double floor = -1)
    {
        var x = guess;
        for (var i = 0; i < 100; i++)
        {
            var y = f(x);
            if (!double.IsFinite(y)) break;
            var h = 1e-7 * Math.Max(1e-3, Math.Abs(x));
            var slope = (f(x + h) - f(x - h)) / (2 * h);
            if (slope == 0 || !double.IsFinite(slope)) break;
            var next = x - y / slope;
            if (next <= floor) next = (x + floor) / 2;
            if (Math.Abs(next - x) <= 1e-12 * Math.Max(1, Math.Abs(x))) return next;
            x = next;
        }
        double low = floor + 1e-9, previous = f(low);
        for (var high = floor + 0.01; high < 1e7; high = high < 1 ? high + 0.01 : high * 1.3)
        {
            var value = f(high);
            if (double.IsFinite(value) && double.IsFinite(previous) && Math.Sign(value) != Math.Sign(previous))
            {
                double a = low, b = high;
                for (var i = 0; i < 100; i++)
                {
                    var m = (a + b) / 2;
                    if (Math.Sign(f(m)) == Math.Sign(previous)) a = m;
                    else b = m;
                }
                return (a + b) / 2;
            }
            (low, previous) = (high, value);
        }
        throw new EvalError(CellError.Num);
    }

    private static double PresentValue(double rate, IReadOnlyList<double> flows)
    {
        double total = 0, factor = 1;
        foreach (var v in flows)
        {
            factor *= 1 + rate;
            total += v / factor;
        }
        return total;
    }

    private static (List<double> Values, List<double> Days) Scheduled(Evaluator ev, in Operand values, in Operand dates)
    {
        var v = ev.Table(values).Cast<CellValue>().Select(x => ev.Number(x)).ToList();
        var d = ev.Table(dates).Cast<CellValue>().Select(x => Math.Floor(Serial(ev, x))).ToList();
        Need(v.Count == d.Count && v.Count > 0 && d.All(x => x >= d[0]));
        return (v, d);
    }

    private static double NetScheduled(double rate, List<double> values, List<double> days)
    {
        double total = 0;
        for (var i = 0; i < values.Count; i++) total += values[i] / Math.Pow(1 + rate, (days[i] - days[0]) / 365);
        return total;
    }

    // ---- coupons ----

    private static DateTime CouponStep(DateTime maturity, int months)
    {
        var end = maturity.Day == DateTime.DaysInMonth(maturity.Year, maturity.Month);
        var d = maturity.AddMonths(months);
        return end ? new DateTime(d.Year, d.Month, DateTime.DaysInMonth(d.Year, d.Month)) : d;
    }

    /// <summary>The coupon dates around a settlement date and the number of coupons still to come.</summary>
    private static (DateTime Previous, DateTime Next, int Count) Coupons(DateTime settlement, DateTime maturity, int frequency)
    {
        var step = 12 / frequency;
        var n = 0;
        while (CouponStep(maturity, -n * step) > settlement) n++;
        return (CouponStep(maturity, -n * step), CouponStep(maturity, -(n - 1) * step), n);
    }

    private static (DateTime Settlement, DateTime Maturity) Term(Evaluator ev, Operand[] a)
    {
        var settlement = Date(ev, a, 0);
        var maturity = Date(ev, a, 1);
        Need(settlement < maturity);
        return (settlement, maturity);
    }

    private static int Basis(Evaluator ev, Operand[] a, int i)
    {
        var basis = ev.Int(a, i);
        Need(basis is >= 0 and <= 4);
        return basis;
    }

    private static int Frequency(Evaluator ev, Operand[] a, int i)
    {
        var f = ev.Int(a, i);
        Need(f is 1 or 2 or 4);
        return f;
    }

    /// <summary>Days of the coupon period, days elapsed in it, days left, coupons left.</summary>
    private static (double Period, double Elapsed, double Left, int Count) CouponDays(DateTime settlement, DateTime maturity, int frequency, int basis)
    {
        var (previous, next, n) = Coupons(settlement, maturity, frequency);
        var period = basis switch { 1 => (next - previous).TotalDays, 3 => 365.0 / frequency, _ => 360.0 / frequency };
        var elapsed = DayCount.Days(previous, settlement, basis);
        var left = basis switch { 0 => period - elapsed, 4 => DayCount.Days360(settlement, next, true), _ => (next - settlement).TotalDays };
        return (period, elapsed, left, n);
    }

    private static double BondPrice(DateTime settlement, DateTime maturity, double rate, double yield, double redemption, int frequency, int basis)
    {
        var (period, elapsed, _, n) = CouponDays(settlement, maturity, frequency, basis);
        var left = period - elapsed;
        var coupon = 100 * rate / frequency;
        var accrued = coupon * elapsed / period;
        if (n == 1) return (redemption + coupon) / (1 + yield / frequency * left / period) - accrued;
        var price = redemption / Math.Pow(1 + yield / frequency, n - 1 + left / period);
        for (var k = 1; k <= n; k++) price += coupon / Math.Pow(1 + yield / frequency, k - 1 + left / period);
        return price - accrued;
    }

    private static double MacaulayDuration(Evaluator ev, Operand[] a)
    {
        var (settlement, maturity) = Term(ev, a);
        double coupon = ev.Num(a, 2), yield = ev.Num(a, 3);
        int frequency = Frequency(ev, a, 4), basis = Basis(ev, a, 5);
        Need(coupon >= 0 && yield >= 0);
        var (period, elapsed, _, n) = CouponDays(settlement, maturity, frequency, basis);
        var first = (period - elapsed) / period;
        double weighted = 0, total = 0;
        for (var k = 1; k <= n; k++)
        {
            var t = k - 1 + first;
            var flow = 100 * coupon / frequency + (k == n ? 100 : 0);
            var value = flow / Math.Pow(1 + yield / frequency, t);
            weighted += t * value;
            total += value;
        }
        return weighted / total / frequency;
    }

    private static double Discounting(Evaluator ev, Operand[] a, out DateTime settlement, out DateTime maturity, out double x, out double y, out int basis)
    {
        (settlement, maturity) = Term(ev, a);
        x = ev.Num(a, 2);
        y = ev.Num(a, 3);
        basis = Basis(ev, a, 4);
        return DayCount.Days(settlement, maturity, basis) / DayCount.YearLength(settlement, maturity, basis);
    }

    private static double DecliningBalance(double cost, double salvage, double life, double period, double factor)
    {
        var rate = Math.Min(1, factor / life);
        var book = rate >= 1 ? period == 1 ? cost : 0 : cost * Math.Pow(1 - rate, period - 1);
        var next = rate >= 1 ? 0 : cost * Math.Pow(1 - rate, period);
        var depreciation = book - Math.Max(next, salvage);
        return Math.Max(0, depreciation);
    }

    static partial void RegisterFinance()
    {
        Scalar("PMT", 3, 5, (ev, a) => Checked(Payment(ev.Num(a, 0), ev.Num(a, 1), ev.Num(a, 2), ev.Num(a, 3), ev.Num(a, 4) != 0)));
        Scalar("FV", 3, 5, (ev, a) => Checked(FutureValue(ev.Num(a, 0), ev.Num(a, 1), ev.Num(a, 2), ev.Num(a, 3), ev.Num(a, 4) != 0)));
        Scalar("PV", 3, 5, (ev, a) =>
        {
            double rate = ev.Num(a, 0), n = ev.Num(a, 1), payment = ev.Num(a, 2), fv = ev.Num(a, 3);
            if (rate == 0) return -(fv + payment * n);
            var g = Growth(rate, n);
            return Checked(-(fv + payment * (ev.Num(a, 4) != 0 ? 1 + rate : 1) * (g - 1) / rate) / g);
        });
        Scalar("NPER", 3, 5, (ev, a) =>
        {
            double rate = ev.Num(a, 0), payment = ev.Num(a, 1), pv = ev.Num(a, 2), fv = ev.Num(a, 3);
            if (rate == 0)
            {
                Need(payment != 0);
                return -(pv + fv) / payment;
            }
            var p = payment * (ev.Num(a, 4) != 0 ? 1 + rate : 1) / rate;
            return Checked(Math.Log((p - fv) / (pv + p)) / Math.Log(1 + rate));
        });
        Scalar("RATE", 3, 6, (ev, a) =>
        {
            double n = ev.Num(a, 0), payment = ev.Num(a, 1), pv = ev.Num(a, 2), fv = ev.Num(a, 3), guess = ev.Num(a, 5, 0.1);
            var atStart = ev.Num(a, 4) != 0;
            Need(n > 0);
            var r = Root(r => r == 0 ? pv + payment * n + fv : pv * Growth(r, n) + payment * (atStart ? 1 + r : 1) * (Growth(r, n) - 1) / r + fv, guess);
            // Everything lost at once is no answer.
            Need(r > -0.999999);
            return r;
        });
        Scalar("IPMT", 4, 6, (ev, a) => Checked(InterestPart(ev.Num(a, 0), ev.Num(a, 1), ev.Num(a, 2), ev.Num(a, 3), ev.Num(a, 4), ev.Num(a, 5) != 0)));
        Scalar("PPMT", 4, 6, (ev, a) =>
        {
            double rate = ev.Num(a, 0), period = ev.Num(a, 1), n = ev.Num(a, 2), pv = ev.Num(a, 3), fv = ev.Num(a, 4);
            var atStart = ev.Num(a, 5) != 0;
            var interest = InterestPart(rate, period, n, pv, fv, atStart);
            return Checked(Payment(rate, n, pv, fv, atStart) - interest);
        });
        Scalar("CUMIPMT", 6, 6, (ev, a) => Cumulative(ev, a, true));
        Scalar("CUMPRINC", 6, 6, (ev, a) => Cumulative(ev, a, false));
        Scalar("ISPMT", 4, 4, (ev, a) =>
        {
            double rate = ev.Num(a, 0), period = ev.Num(a, 1), n = ev.Num(a, 2), pv = ev.Num(a, 3);
            Need(n != 0);
            return pv * rate * (period / n - 1);
        });
        Fn("NPV", 2, Many, "SR", (ev, a) =>
        {
            var rate = ev.Num(a, 0);
            var flows = ev.NumberList(a, 1);
            return rate == -1 ? CellError.Div0 : Checked(PresentValue(rate, flows));
        });
        Fn("IRR", 1, 2, "RS", (ev, a) =>
        {
            var flows = ev.NumberList([a[0]]);
            Need(flows.Any(v => v > 0) && flows.Any(v => v < 0));
            return Root(r => PresentValue(r, flows), ev.Num(a, 1, 0.1));
        });
        Fn("MIRR", 3, 3, "RSS", (ev, a) =>
        {
            var flows = ev.NumberList([a[0]]);
            double finance = ev.Num(a, 1), reinvest = ev.Num(a, 2), gains = 0, costs = 0;
            var n = flows.Count;
            for (var i = 0; i < n; i++)
                if (flows[i] > 0) gains += flows[i] * Math.Pow(1 + reinvest, n - 1 - i);
                else costs += flows[i] / Math.Pow(1 + finance, i);
            if (costs == 0 || n < 2) return CellError.Div0;
            return Math.Pow(-gains / costs, 1.0 / (n - 1)) - 1;
        });
        Fn("XNPV", 3, 3, "SRR", (ev, a) =>
        {
            var rate = ev.Num(a, 0);
            var (values, days) = Scheduled(ev, a[1], a[2]);
            Need(rate > 0);
            return NetScheduled(rate, values, days);
        });
        Fn("XIRR", 2, 3, "RRS", (ev, a) =>
        {
            var (values, days) = Scheduled(ev, a[0], a[1]);
            Need(values.Any(v => v > 0) && values.Any(v => v < 0));
            return Root(r => NetScheduled(r, values, days), ev.Num(a, 2, 0.1));
        });
        Fn("FVSCHEDULE", 2, 2, "SR", (ev, a) =>
        {
            var value = ev.Num(a, 0);
            foreach (var v in ev.Table(a[1])) value *= 1 + ev.Number(v);
            return value;
        });
        Scalar("EFFECT", 2, 2, (ev, a) =>
        {
            double rate = ev.Num(a, 0), n = Math.Floor(ev.Num(a, 1));
            Need(rate > 0 && n >= 1);
            return Math.Pow(1 + rate / n, n) - 1;
        });
        Scalar("NOMINAL", 2, 2, (ev, a) =>
        {
            double rate = ev.Num(a, 0), n = Math.Floor(ev.Num(a, 1));
            Need(rate > 0 && n >= 1);
            return (Math.Pow(1 + rate, 1 / n) - 1) * n;
        });
        Scalar("PDURATION", 3, 3, (ev, a) =>
        {
            double rate = ev.Num(a, 0), pv = ev.Num(a, 1), fv = ev.Num(a, 2);
            Need(rate > 0 && pv > 0 && fv > 0);
            return (Math.Log(fv) - Math.Log(pv)) / Math.Log(1 + rate);
        });
        Scalar("RRI", 3, 3, (ev, a) =>
        {
            double n = ev.Num(a, 0), pv = ev.Num(a, 1), fv = ev.Num(a, 2);
            Need(n > 0 && pv != 0);
            return Checked(Math.Pow(fv / pv, 1 / n) - 1);
        });
        Scalar("DOLLARDE", 2, 2, (ev, a) => Fractional(ev, a, true));
        Scalar("DOLLARFR", 2, 2, (ev, a) => Fractional(ev, a, false));

        // ---- depreciation ----
        Scalar("SLN", 3, 3, (ev, a) =>
        {
            var life = ev.Num(a, 2);
            return life == 0 ? CellError.Div0 : (ev.Num(a, 0) - ev.Num(a, 1)) / life;
        });
        Scalar("SYD", 4, 4, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 1), life = ev.Num(a, 2), period = ev.Num(a, 3);
            Need(life > 0 && period > 0 && period <= life && salvage >= 0);
            return (cost - salvage) * (life - period + 1) * 2 / (life * (life + 1));
        });
        Scalar("DB", 4, 5, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 1), life = ev.Num(a, 2), period = Math.Floor(ev.Num(a, 3)), month = Math.Floor(ev.Num(a, 4, 12));
            Need(cost >= 0 && salvage >= 0 && life > 0 && period >= 1 && month is >= 1 and <= 12 && period <= life + (month < 12 ? 1 : 0) && period < 100000);
            if (cost == 0) return 0.0;
            var rate = RoundTo(1 - Math.Pow(salvage / cost, 1 / life), 3);
            var first = cost * rate * month / 12;
            if (period == 1) return first;
            double total = first, current = 0;
            for (var i = 2; i <= period; i++)
            {
                current = i == Math.Floor(life) + 1 ? (cost - total) * rate * (12 - month) / 12 : (cost - total) * rate;
                total += current;
            }
            return current;
        });
        Scalar("DDB", 4, 5, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 1), life = ev.Num(a, 2), period = ev.Num(a, 3), factor = ev.Num(a, 4, 2);
            Need(cost >= 0 && salvage >= 0 && life > 0 && period > 0 && period <= life && factor > 0);
            return DecliningBalance(cost, salvage, life, period, factor);
        });
        Scalar("VDB", 5, 7, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 1), life = ev.Num(a, 2), from = ev.Num(a, 3), to = ev.Num(a, 4), factor = ev.Num(a, 5, 2);
            var keepDeclining = ev.Flag(a, 6);
            Need(cost >= 0 && salvage >= 0 && life > 0 && from >= 0 && to >= from && to <= life && factor > 0 && life < 100000);
            double book = cost, total = 0;
            for (var p = 0; p < Math.Ceiling(to); p++)
            {
                var declining = Math.Max(0, Math.Min(book * factor / life, book - salvage));
                var straight = Math.Max(0, (book - salvage) / (life - p));
                var d = !keepDeclining && straight > declining ? straight : declining;
                var share = Math.Max(0, Math.Min(to, p + 1) - Math.Max(from, p));
                total += d * share;
                book -= d;
            }
            return total;
        });
        Scalar("AMORLINC", 6, 7, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 3), period = Math.Floor(ev.Num(a, 4)), rate = ev.Num(a, 5);
            DateTime bought = Date(ev, a, 1), first = Date(ev, a, 2);
            var basis = Basis(ev, a, 6);
            Need(cost > 0 && salvage >= 0 && salvage <= cost && period >= 0 && rate > 0);
            var full = cost * rate;
            var initial = DayCount.Fraction(bought, first, basis) * full;
            var whole = Math.Floor((cost - salvage - initial) / full);
            if (period == 0) return Math.Min(initial, cost - salvage);
            if (period <= whole) return full;
            return period == whole + 1 ? Math.Max(0, cost - salvage - full * whole - initial) : 0;
        });

        // ---- securities ----
        Scalar("COUPPCD", 3, 4, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            Basis(ev, a, 3);
            return Dates.FromDate(Coupons(s, m, Frequency(ev, a, 2)).Previous, ev.Date1904);
        });
        Scalar("COUPNCD", 3, 4, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            Basis(ev, a, 3);
            return Dates.FromDate(Coupons(s, m, Frequency(ev, a, 2)).Next, ev.Date1904);
        });
        Scalar("COUPNUM", 3, 4, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            Basis(ev, a, 3);
            return Coupons(s, m, Frequency(ev, a, 2)).Count;
        });
        Scalar("COUPDAYBS", 3, 4, (ev, a) => { var (s, m) = Term(ev, a); return CouponDays(s, m, Frequency(ev, a, 2), Basis(ev, a, 3)).Elapsed; });
        Scalar("COUPDAYS", 3, 4, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            int frequency = Frequency(ev, a, 2), basis = Basis(ev, a, 3);
            if (basis != 1) return CouponDays(s, m, frequency, basis).Period;
            // Counted to the same day of the month here, although a coupon after the last of February is at the end of its month.
            var previous = Coupons(s, m, frequency).Previous;
            return (previous.AddMonths(12 / frequency) - previous).TotalDays;
        });
        Scalar("COUPDAYSNC", 3, 4, (ev, a) => { var (s, m) = Term(ev, a); return CouponDays(s, m, Frequency(ev, a, 2), Basis(ev, a, 3)).Left; });
        Scalar("PRICE", 6, 7, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            double rate = ev.Num(a, 2), yield = ev.Num(a, 3), redemption = ev.Num(a, 4);
            Need(rate >= 0 && yield >= 0 && redemption > 0);
            return BondPrice(s, m, rate, yield, redemption, Frequency(ev, a, 5), Basis(ev, a, 6));
        });
        Scalar("YIELD", 6, 7, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            double rate = ev.Num(a, 2), price = ev.Num(a, 3), redemption = ev.Num(a, 4);
            int frequency = Frequency(ev, a, 5), basis = Basis(ev, a, 6);
            Need(rate >= 0 && price > 0 && redemption > 0);
            var (period, elapsed, _, n) = CouponDays(s, m, frequency, basis);
            if (n == 1)
            {
                var coupon = rate / frequency;
                var paid = price / 100 + elapsed / period * coupon;
                return (redemption / 100 + coupon - paid) / paid * frequency * period / DayCount.Days(s, m, basis);
            }
            return Root(y => BondPrice(s, m, rate, y, redemption, frequency, basis) - price, 0.1);
        });
        Scalar("DURATION", 5, 6, (ev, a) => MacaulayDuration(ev, a));
        Scalar("MDURATION", 5, 6, (ev, a) => MacaulayDuration(ev, a) / (1 + ev.Num(a, 3) / Frequency(ev, a, 4)));
        Scalar("DISC", 4, 5, (ev, a) =>
        {
            var years = Discounting(ev, a, out _, out _, out var price, out var redemption, out _);
            Need(price > 0 && redemption > 0);
            return (redemption - price) / redemption / years;
        });
        Scalar("PRICEDISC", 4, 5, (ev, a) =>
        {
            var years = Discounting(ev, a, out _, out _, out var discount, out var redemption, out _);
            Need(discount > 0 && redemption > 0);
            return redemption - discount * redemption * years;
        });
        Scalar("YIELDDISC", 4, 5, (ev, a) =>
        {
            var years = Discounting(ev, a, out _, out _, out var price, out var redemption, out _);
            Need(price > 0 && redemption > 0);
            return (redemption - price) / price / years;
        });
        Scalar("INTRATE", 4, 5, (ev, a) =>
        {
            var years = Discounting(ev, a, out _, out _, out var investment, out var redemption, out _);
            Need(investment > 0 && redemption > 0);
            return (redemption - investment) / investment / years;
        });
        Scalar("RECEIVED", 4, 5, (ev, a) =>
        {
            var years = Discounting(ev, a, out _, out _, out var investment, out var discount, out _);
            Need(investment > 0 && discount > 0 && discount * years < 1);
            return investment / (1 - discount * years);
        });
        Scalar("PRICEMAT", 5, 6, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            var issue = Date(ev, a, 2);
            double rate = ev.Num(a, 3), yield = ev.Num(a, 4);
            var basis = Basis(ev, a, 5);
            Need(rate >= 0 && yield >= 0);
            var year = DayCount.YearLength(issue, s, basis);
            double total = DayCount.Days(issue, m, basis) / year, elapsed = DayCount.Days(issue, s, basis) / year, left = DayCount.Days(s, m, basis) / year;
            return (100 + total * rate * 100) / (1 + left * yield) - elapsed * rate * 100;
        });
        Scalar("YIELDMAT", 5, 6, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            var issue = Date(ev, a, 2);
            double rate = ev.Num(a, 3), price = ev.Num(a, 4);
            var basis = Basis(ev, a, 5);
            Need(rate >= 0 && price > 0);
            var year = DayCount.YearLength(issue, s, basis);
            double total = DayCount.Days(issue, m, basis) / year, elapsed = DayCount.Days(issue, s, basis) / year, left = DayCount.Days(s, m, basis) / year;
            return ((1 + total * rate) / (price / 100 + elapsed * rate) - 1) / left;
        });
        Scalar("ACCRINTM", 3, 5, (ev, a) =>
        {
            DateTime issue = Date(ev, a, 0), settlement = Date(ev, a, 1);
            double rate = ev.Num(a, 2), par = ev.Num(a, 3, 1000);
            var basis = Basis(ev, a, 4);
            Need(issue < settlement && rate > 0 && par > 0);
            return par * rate * DayCount.Days(issue, settlement, basis) / DayCount.YearLength(issue, settlement, basis);
        });
        Fn("ACCRINT", 6, 8, "SSSSSSSB", (ev, a) =>
        {
            DateTime issue = Date(ev, a, 0), first = Date(ev, a, 1), settlement = Date(ev, a, 2);
            double rate = ev.Num(a, 3), par = ev.Num(a, 4, 1000);
            int frequency = Frequency(ev, a, 5), basis = Basis(ev, a, 6);
            Need(issue < settlement && rate > 0 && par > 0);
            // The method argument changes nothing in Excel, whatever its help says.
            var start = issue;
            // Whole and partial coupon periods between the start and the settlement, counted back from the first interest date.
            var step = 12 / frequency;
            var k = 0;
            while (CouponStep(first, -k * step) > start) k++;
            double periods = 0;
            // Parts of any period are measured by the one that ends with the first interest.
            var length = PeriodLength(CouponStep(first, -step), first, frequency, basis);
            for (var i = k; CouponStep(first, -i * step) < settlement; i--)
            {
                DateTime from = CouponStep(first, -i * step), to = CouponStep(first, -(i - 1) * step);
                DateTime a1 = from > start ? from : start, a2 = to < settlement ? to : settlement;
                if (a2 <= a1) continue;
                periods += a1 == from && a2 == to ? 1 : DayCount.Days(a1, a2, basis) / length;
            }
            return par * rate / frequency * periods;
        });
        Scalar("TBILLEQ", 3, 3, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            var discount = ev.Num(a, 2);
            var days = (m - s).TotalDays;
            Need(discount > 0 && m <= s.AddYears(1));
            if (days <= 182) return 365 * discount / (360 - discount * days);
            var price = (100 - discount * 100 * days / 360) / 100;
            var year = days == 366 ? 366.0 : 365.0;
            double b = days / year, c = 2 * b - 1;
            return (-2 * b + 2 * Math.Sqrt(b * b - c * (1 - 1 / price))) / c;
        });
        Scalar("TBILLPRICE", 3, 3, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            var discount = ev.Num(a, 2);
            Need(discount > 0 && m <= s.AddYears(1));
            var price = 100 * (1 - discount * (m - s).TotalDays / 360);
            Need(price > 0);
            return price;
        });
        Scalar("TBILLYIELD", 3, 3, (ev, a) =>
        {
            var (s, m) = Term(ev, a);
            var price = ev.Num(a, 2);
            Need(price > 0 && m <= s.AddYears(1));
            return (100 - price) / price * 360 / (m - s).TotalDays;
        });
    }

    private static Operand Fractional(Evaluator ev, Operand[] a, bool toDecimal)
    {
        double x = ev.Num(a, 0), fraction = Math.Floor(ev.Num(a, 1));
        Need(fraction >= 0);
        if (fraction == 0) return CellError.Div0;
        var scale = Math.Pow(10, Math.Ceiling(Math.Log10(fraction)));
        var whole = Math.Truncate(x);
        return toDecimal ? whole + (x - whole) * scale / fraction : whole + (x - whole) * fraction / scale;
    }
}
