from bisect import bisect_right
from datetime import date, datetime
from statistics import stdev
from string import capwords

from mtgo_sheets.config import CONFIG
from mtgo_sheets.models import CardDef, CardRow, ExtPriceMap, Transaction

# Sentinels for external price sources
INVALID_EXT_BUY_PRICE = 0
INVALID_EXT_SELL_PRICE = 999

class WatchlistEntry:
    """Price history / tracking data (alerts, qty owned, etc) for one card / spreadsheet row."""

    def __init__(
        self,
        vals: CardRow,
        card_def: CardDef,
        price_hist: list[float],
        ext_prices: ExtPriceMap | None = None,
    ) -> None:
        """Initialize pricing history stats and tracking metadata."""
        self.active = True

        self.id = card_def.id
        self.name = capwords(card_def.name)
        self.set_code = card_def.set_code.upper()
        self.foil = card_def.foil

        qty = vals.get("qty")
        self.qty = int(qty) if qty is not None else 0
        if self.qty == -1:
            self.active = False # Don't include suggested cards that have no modifications
        self.tag = vals.get("tag", "")
        self.notes = vals.get("notes", "")
        if self.notes is not None and "| failed" in self.notes:
            self.notes = self.notes.split("| failed")[0]
        if self.tag == "auto":
            self.tag = ""

        purchase_date = vals.get("last_purchase_date")
        if isinstance(purchase_date, datetime):
            purchase_date = purchase_date.date()
        self.last_purchase_date = purchase_date or CONFIG.today

        # Prices
        self.pending_order = vals.get("order")
        self.price_hist = price_hist
        self.age = len(self.price_hist) - bisect_right(self.price_hist, 0)

        self._set_best_prices(ext_prices)
        self._set_price_data(vals.get("purchase_price"))
        self._set_alerts(vals)

    def buy(self, buy_qty: int, price: float | None = None, extra_notes: str = "") -> Transaction:
        """Update price, ownership, and alert fields to reflect a purchasing event."""
        if price is None:
            price = self.sell_price

        self.qty = max(0, self.qty)
        self.active = True
        total_qty = int(self.qty + buy_qty)
        avg_purchase_price = ((self.purchase_price * self.qty) + (price * buy_qty)) / total_qty
        self.purchase_price = round(avg_purchase_price, 3)
        self.qty = total_qty

        self.last_purchase_date = CONFIG.today
        if self.buy_target is not None and price <= self.buy_target:
            # clear unless it has been adjusted up
            self.buy_target = None
            self.buy_target_rule = ""
        self.hit = ""
        self.alert_msg = ""

        return Transaction(
            action="buy",
            id=self.id,
            name=self.name,
            price_each=price,
            qty=buy_qty,
            vendor=self.buy_from,
            holdings=total_qty,
            notes=" - ".join(note for note in [self.notes, extra_notes] if note) or None,
        )

    def sell(self, sell_qty: int, price: float | None = None, extra_notes: str = "") -> Transaction:
        """Update price and ownership fields to reflect a selling event."""
        if price is None:
            price = self.buy_price
        remaining_qty = int(self.qty - sell_qty)
        self.qty = remaining_qty

        if remaining_qty <= 0:
            self.sell_target = None
            self.sell_target_rule = ""
        self.hit = ""
        self.alert_msg = ""

        return Transaction(
            action="sell",
            id=self.id,
            name=self.name,
            price_each=price,
            net_each=(price - self.purchase_price),
            qty=sell_qty,
            vendor=self.sell_to,
            holdings=remaining_qty,
            notes=" - ".join(note for note in [self.notes, extra_notes] if note) or None,
        )

    def arbitrage(self, qty: int, prices: list[float]) -> Transaction:
        """Calculate buy, sell, and profit for an arbitrage order.

        Return the arbitrage transaction.
        Used for orders like 'a[qty];<price1>;<price2>' where 0 or 2 prices are provided.
        """
        if len(prices) == 2:
            buy_price = min(prices)
            sell_price = max(prices)
        elif len(prices) == 0:
            buy_price = self.sell_price
            sell_price = self.buy_price
        else:
            raise ValueError(f"Arbitrage order expected 2 prices but received {len(prices)}: {prices}")

        return Transaction(
            action="arb",
            id=self.id,
            name=self.name,
            price_each=buy_price,
            net_each=(sell_price - buy_price),
            qty=qty,
            vendor=f"{self.buy_from} -> {self.sell_to}",
            holdings=self.qty,
        )

    def revise(self, qty: int, prices: list[float], old: Transaction) -> Transaction:
        """Update the entry based on the order revision.

        Return the revision transaction.
        Used for orders like 'r[qty];<price1>;<price2>' where 0 to 2 prices are provided.
        """
        price_each = prices[0] if len(prices) > 0 else float(old.price_each)
        net_each = None
        old_cmd = f"{old.action[0]}{int(old.qty)};{old.price_each}"
        qty_diff = old.qty - qty

        if old.action == "sell":
            self.qty += qty_diff
            holdings = self.qty

            net_each = float(price_each - self.purchase_price)

            if qty_diff > 0:
                # Didn't fulfill the entire order - Restore preference to buy more at the previously paid price
                self.sell_target = old.price_each
                self.sell_target_rule = str(old.price_each)

        elif old.action == "buy":
            if qty_diff != self.qty:
                self.purchase_price = round(
                    ((self.purchase_price * self.qty)
                        - (old.qty * float(old.price_each))
                        + (qty * price_each))
                        / (self.qty - qty_diff),
                    3,
                )
            self.qty -= qty_diff
            holdings = self.qty

            if qty_diff <= 0:
                # Successfully fulfilled the entire order - Don't need to buy any more
                self.buy_target = old.price_each
                self.buy_target_rule = str(old.price_each)

        elif old.action == "arb":
            holdings = self.qty
            if len(prices) > 1:
                sell_price = max(prices)
                buy_price = min(prices)
            else:
                sell_price = old.net_each + old.price_each # type: ignore reportOptionalOperand
                buy_price = old.price_each
            price_each = buy_price
            net_each = sell_price - buy_price
        else:
            raise ValueError(f"Unknown action {old.action}")

        revised_fields = {
            "action": "revise",
            "old_action": old.action,
            "old_cmd": old_cmd,
            "price_each": price_each,
            "net_each": net_each,
            "qty": qty,
            "holdings": holdings,
        }

        return old.model_copy(update=revised_fields)

    def to_dict(self) -> CardRow:
        """Return a dict containing all xlsx col names mapped to this entry's attributes."""
        data = {}

        # Card + Entry Metadata
        data["id"]                  = self.id
        data["name"]                = self.name
        data["set"]                 = self.set_code
        data["notes"]               = self.notes
        data["tag"]                 = self.tag
        data["foil"]                = self.foil
        data["last_purchase_date"]  = self.last_purchase_date
        data["qty"]                 = self.qty

        # Prices
        data["purchase_price"]      = self.purchase_price
        data["sell_price"]          = self.sell_price
        data["buy_price"]           = self.buy_price
        data["buy_from"]            = self.buy_from
        data["sell_to"]             = self.sell_to

        # Alerts
        data["hit"]                 = self.hit
        data["buy_target_rule"]     = self.buy_target_rule
        data["sell_target_rule"]    = self.sell_target_rule

        # Add price trends: min, variance, etc.
        data.update(self.price_data)

        return {
            attr_name: ("" if value is None else value)
            for attr_name, value in data.items()
        }

    def _set_best_prices(self, ext_prices: ExtPriceMap | None = None) -> None:
        """Select the best buy/sell vendors based on external price data.

        Initialize state for: self.buy_from, self.sell_to, self.buy_price, self.sell_price.
        """
        id_str = str(self.id)
        if ext_prices and any(id_str in vendor_prices for vendor_prices in ext_prices.values()):
            # Only consider vendors that have stock
            active_vendors = [v for v, p in ext_prices.items() if id_str in p]

            # buy price = what the vendor will pay for this card - we sell_to that vendor
            # Historical DB prices are NEVER considered here since they are sell prices
            sell_to = max(
                active_vendors,
                key=lambda vendor: ext_prices[vendor][id_str].get("buy", INVALID_EXT_BUY_PRICE),
            )

            buy_price = ext_prices[sell_to][id_str].get("buy", INVALID_EXT_BUY_PRICE)

            if buy_price <= INVALID_EXT_BUY_PRICE:
                sell_to = "None"
                buy_price = INVALID_EXT_BUY_PRICE

            # sell price = what we pay to buy from the vendor - we buy_from that vendor
            buy_from = min(
                active_vendors,
                key=lambda vendor: ext_prices[vendor][id_str].get("sell", INVALID_EXT_SELL_PRICE),
            )

            # Use the historical DB sell price if it beats the best external price
            sell_price = ext_prices[buy_from][id_str].get("sell", INVALID_EXT_SELL_PRICE)
            if sell_price >= INVALID_EXT_SELL_PRICE or (
                CONFIG.default_vendor not in active_vendors and self.price_hist[-1] < sell_price
            ):
                sell_price = self.price_hist[-1]
                buy_from = CONFIG.default_vendor

        else:
            buy_from = CONFIG.default_vendor
            sell_to = CONFIG.default_vendor
            buy_price = 0
            sell_price = self.price_hist[-1]

        self.buy_from = buy_from
        self.sell_to = sell_to
        self.buy_price = buy_price
        self.sell_price = sell_price

    def _set_alerts(self, vals: CardRow) -> None:
        """Evaluate if any alerts are triggered.

        Initialize state for: self.buy_target, self.sell_target, self.hit, self.alert_msg.
        """
        self.buy_target_rule = vals.get("buy_target_rule")
        self.sell_target_rule = vals.get("sell_target_rule")

        if self.buy_target_rule is not None and not isinstance(self.buy_target_rule, str):
            self.buy_target_rule = float(self.buy_target_rule)

        if self.sell_target_rule is not None and not isinstance(self.sell_target_rule, str):
            self.sell_target_rule = float(self.sell_target_rule)

        buy_rule = "" if self.buy_target_rule is None else str(self.buy_target_rule)
        sell_rule = "" if self.sell_target_rule is None else str(self.sell_target_rule)

        self.buy_target = self._calculate_alert_target(buy_rule, self.purchase_price, self.last_purchase_date)
        self.sell_target = self._calculate_alert_target(sell_rule, self.purchase_price, self.last_purchase_date)

        # Activate a suggestion if triggers are provided for it
        if self.buy_target or self.sell_target:
            self.active = True
            self.qty = max(0, self.qty)

        if (self.buy_target or self.sell_target) and ((self.buy_price - self.sell_price) >= CONFIG.min_arb_thresh):
            self.hit = "Arb"
            net = self.buy_price - self.sell_price
            self.alert_msg = f"{self.name:<26} | Sell: {self.sell_price} - Buy: {self.buy_price} - Net: {net:.3f}"
        elif self.buy_target and self.sell_price <= self.buy_target:
            self.hit = "Buy"
            self.alert_msg = f"{self.name:<26} | Target: {self.buy_target} - Actual: {self.sell_price}"
        elif self.sell_target is not None and self.buy_price >= self.sell_target:
            self.hit = "Sell"
            self.alert_msg = f"{self.name:<26} | Target: {self.sell_target} - Actual: {self.buy_price}"
        else:
            self.hit = ""
            self.alert_msg = ""

    def _set_price_data(self, purchase_price: float | None ) -> None:
        """Calculate price trend statistics.

        Stats include price minimum maximum, change, volatility, etc. at various intervals.
        Initialize state for: self.purchase_price, self.stats.
        """
        stats = {}

        if purchase_price is None or purchase_price <= 0:
            self.purchase_price = self.sell_price
        else:
            self.purchase_price = float(purchase_price)

        # The first few weeks are likely to have anomalous prices. Skip them if specified in the config
        skipped_days = CONFIG.skip_first_n_days
        prices = self.price_hist[-self.age + skipped_days:]

        # Historical prices are used for long-term trends instead of external prices that may be more accurate today
        today_price = prices[-1]

        stats["today_price"]    = today_price
        # stats["purchase_price"] = self.purchase_price
        stats["min"]            = min(prices)
        stats["max"]            = max(prices)

        prices_6_mo             = prices[-min(180, len(prices)):]
        stats["min_6_mo"]       = min(prices_6_mo)
        stats["max_6_mo"]       = max(prices_6_mo)

        # Note: Goatbot actually displays 8d / 1m+1d deltas on their graphs
        if self.age >= 7 + skipped_days:
            stats["7d_delta"] = today_price - prices[-7]
            stats["7d_volatility"] = self._calculate_volatility(prices[-7:])
        else:
            stats["7d_delta"] = "N/A"
            stats["7d_volatility"] = "N/A"

        if self.age >= 30 + skipped_days:
            stats["30d_delta"] = today_price - prices[-30]
            stats["30d_volatility"] = self._calculate_volatility(prices[-30:])
        else:
            stats["30d_delta"] = "N/A"
            stats["30d_volatility"] = "N/A"

        stats["delta"] = today_price - self.purchase_price
        stats["delta_pct"] = round((stats["delta"] / self.purchase_price), 4) # Excel will multiply by 100%

        self.price_data = stats

    def _calculate_alert_target(self, alert_rule: str, purchase_price: float, card_date: date) -> float | None:
        """Calculate the target price for an alert based on date and card price.

        Parses alerts with multiple date windows and prices defined by addition/multiplication operations.
        Example: 1.50 | day=14;mult=1.20;add=0.20 | day=28;price=0
        """
        alert_rule = alert_rule.replace(" ", "")
        if not alert_rule:
            return None

        # Return the rule directly if it is a simple price
        try:
            return round(float(alert_rule), 3)
        except ValueError:
            pass

        # Calculate the price for the rightmost day such that the current day is on or after its threshold
        date_offset = (CONFIG.today - card_date).days
        active_fields = {}

        for window in alert_rule.split("|"):
            try:
                fields = {"price": float(window)}
            except ValueError:
                fields_strs = [field.split("=") for field in window.strip().split(";")]
                fields = {field[0]: float(field[1]) for field in fields_strs}

            if fields.get("day", 0) > date_offset:
                break

            active_fields = fields

        price = float(active_fields.get("price", purchase_price))
        mult = float(active_fields.get("mult", "1"))
        add = float(active_fields.get("add", "0"))

        return round(price * mult + add, 3)

    def _calculate_volatility(self, prices: list[float]) -> float:
        """Calculate price volatility using standard deviation of daily returns on the given price list subset."""
        returns = [
            (prices[i] - prices[i - 1]) / prices[i - 1]
            for i in range(1, len(prices))
            if prices[i - 1] != 0
        ]
        return stdev(returns) if len(returns) > 1 else 0.0
