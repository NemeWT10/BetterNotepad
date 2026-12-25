namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>Length of a coupon period as the basis sees it.</summary>
    private static double PeriodLength(Day from, Day to, int frequency, int basis) => basis switch { 1 => to - from, 3 => 365.0 / frequency, _ => 360.0 / frequency };

    /// <summary>How many regular coupon periods lie between two dates, parts of periods by days. The periods are laid out from an anchor date.</summary>
    private static double Periods(Day anchor, Day from, Day to, int frequency, int basis, bool actual = false)
    {
        var step = 12 / frequency;
        var k = 0;
        while (CouponStep(anchor, k * step) > from) k--;
        while (CouponStep(anchor, (k + 1) * step) <= from) k++;
        Need(CouponStep(anchor, k * step).Serial > 0);
        double total = 0;
        for (; CouponStep(anchor, k * step) < to; k++)
        {
            Day a = CouponStep(anchor, k * step), b = CouponStep(anchor, (k + 1) * step);
            Day start = a > from ? a : from, end = b < to ? b : to;
            total += start == a && end == b ? 1 : DayCount.Days(start, end, basis) / PeriodLength(a, b, frequency, actual && basis is 2 or 3 ? 1 : basis);
        }
        return total;
    }

    /// <summary>Price of a bond whose first coupon period is shorter or longer than the others.</summary>
    private static double OddFirstPrice(Day settlement, Day maturity, Day issue, Day first, double rate, double yield, double redemption, int frequency, int basis)
    {
        var coupon = 100 * rate / frequency;
        var growth = 1 + yield / frequency;
        var step = 12 / frequency;
        var n = 0;
        while (CouponStep(first, n * step) < maturity) n++;
        // Whole regular periods between the settlement and the first coupon, and the part before them.
        var whole = 0;
        while (CouponStep(first, -(whole + 1) * step) > settlement) whole++;
        Day next = CouponStep(first, -whole * step), previous = CouponStep(first, -(whole + 1) * step);
        var length = PeriodLength(previous, next, frequency, basis);
        var part = (basis is 0 or 4 ? DayCount.Days(settlement, next, basis) : next - settlement) / length;
        var wait = whole + part;
        var price = redemption / Math.Pow(growth, n + wait) + coupon * Periods(first, issue, first, frequency, basis) / Math.Pow(growth, wait);
        for (var k = 1; k <= n; k++) price += coupon / Math.Pow(growth, k + wait);
        return price - coupon * Periods(first, issue, settlement, frequency, basis);
    }

    static partial void RegisterOddBonds()
    {
        (Day Settlement, Day Maturity, Day Issue, Day First) FirstDates(Evaluator ev, Operand[] a)
        {
            Day s = Date(ev, a, 0), m = Date(ev, a, 1), i = Date(ev, a, 2), f = Date(ev, a, 3);
            Need(m > f && f > s && s > i);
            // The first coupon is one of those counted back from the maturity.
            var step = 12 / Frequency(ev, a, 7);
            var k = Math.Max(0, (int)((m.Serial - f.Serial) / (30.5 * step)) - 1);
            while (CouponStep(m, -k * step) > f) k++;
            Need(CouponStep(m, -k * step).Serial == f.Serial);
            return (s, m, i, f);
        }

        Scalar("ODDFPRICE", 8, 9, (ev, a) =>
        {
            var (s, m, i, f) = FirstDates(ev, a);
            double rate = ev.Num(a, 4), yield = ev.Num(a, 5), redemption = ev.Num(a, 6);
            Need(rate >= 0 && yield >= 0 && redemption > 0);
            return OddFirstPrice(s, m, i, f, rate, yield, redemption, Frequency(ev, a, 7), Basis(ev, a, 8));
        });
        Scalar("ODDFYIELD", 8, 9, (ev, a) =>
        {
            var (s, m, i, f) = FirstDates(ev, a);
            double rate = ev.Num(a, 4), price = ev.Num(a, 5), redemption = ev.Num(a, 6);
            int frequency = Frequency(ev, a, 7), basis = Basis(ev, a, 8);
            Need(rate >= 0 && price > 0 && redemption > 0);
            return Root(y => OddFirstPrice(s, m, i, f, rate, y, redemption, frequency, basis) - price, rate > 0 ? rate : 0.1, -frequency);
        });

        (double Total, double Elapsed, double Left, double Coupon, double Redemption, int Frequency) Last(Evaluator ev, Operand[] a)
        {
            Day s = Date(ev, a, 0), m = Date(ev, a, 1), last = Date(ev, a, 2);
            Need(m > s && s > last);
            double rate = ev.Num(a, 3), redemption = ev.Num(a, 5);
            int frequency = Frequency(ev, a, 6), basis = Basis(ev, a, 7);
            Need(rate >= 0 && ev.Num(a, 4) >= 0 && redemption > 0);
            return (Periods(last, last, m, frequency, basis, true), Periods(last, last, s, frequency, basis, true), Periods(last, s, m, frequency, basis, true), 100 * rate / frequency, redemption, frequency);
        }

        Scalar("ODDLPRICE", 7, 8, (ev, a) =>
        {
            var (total, elapsed, left, coupon, redemption, frequency) = Last(ev, a);
            return (redemption + total * coupon) / (1 + left * ev.Num(a, 4) / frequency) - elapsed * coupon;
        });
        Scalar("ODDLYIELD", 7, 8, (ev, a) =>
        {
            var (total, elapsed, left, coupon, redemption, frequency) = Last(ev, a);
            var price = ev.Num(a, 4);
            Need(price > 0);
            return ((redemption + total * coupon) / (price + elapsed * coupon) - 1) * frequency / left;
        });
        Scalar("AMORDEGRC", 6, 7, (ev, a) =>
        {
            double cost = ev.Num(a, 0), salvage = ev.Num(a, 3), period = Math.Floor(ev.Num(a, 4)), rate = ev.Num(a, 5);
            Day bought = Date(ev, a, 1), first = Date(ev, a, 2);
            var basis = Basis(ev, a, 6);
            Need(cost > 0 && salvage >= 0 && salvage <= cost && period >= 0 && rate > 0 && bought <= first);
            var life = 1 / rate;
            Need(life >= 2 && !(life > 4 && life < 5));
            rate *= life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5;
            var part = RoundTo(DayCount.Fraction(bought, first, basis) * rate * cost, 0);
            cost -= part;
            var rest = cost - salvage;
            // Half of what is left in the last period but one and the same again in the last; nothing below the salvage value.
            var half = Math.Ceiling(life) - 2;
            for (var n = 1; n <= period; n++)
            {
                part = Math.Round((n >= half ? 0.5 : rate) * cost, MidpointRounding.AwayFromZero);
                rest -= part;
                if (rest < 0) return n < period ? 0 : Math.Round(cost * 0.5, MidpointRounding.AwayFromZero);
                if (n < half) cost -= part;
            }
            return part;
        });
    }
}
