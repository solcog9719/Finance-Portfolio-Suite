"""Live market data helper (stock price and USDCOP FX) with clean fallbacks."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass
class MarketSnapshot:
    ticker: str
    precio_accion: float | None
    trm_usdcop: float | None
    fuente: str
    error: str | None = None


def fetch_live_market_data(
    ticker: str,
    fallback_price: float = 262.57,
    fallback_fx: float = 3497.38,
) -> MarketSnapshot:
    """Fetch latest stock price and USDCOP exchange rate via yfinance."""
    try:
        import yfinance as yf  # local import so engine works even offline

        clean_ticker = ticker.strip().upper()
        price: float | None = None
        fx: float | None = None

        t_obj = yf.Ticker(clean_ticker)
        hist = t_obj.history(period="5d")
        if not hist.empty and "Close" in hist.columns:
            price = float(hist["Close"].dropna().iloc[-1])

        fx_obj = yf.Ticker("USDCOP=X")
        fx_hist = fx_obj.history(period="5d")
        if not fx_hist.empty and "Close" in fx_hist.columns:
            fx = float(fx_hist["Close"].dropna().iloc[-1])

        if price is None and fx is None:
            return MarketSnapshot(
                ticker=clean_ticker,
                precio_accion=fallback_price,
                trm_usdcop=fallback_fx,
                fuente="fallback (sin datos en Yahoo Finance)",
                error="No se recibieron cotizaciones recientes.",
            )

        return MarketSnapshot(
            ticker=clean_ticker,
            precio_accion=round(price, 2) if price is not None else fallback_price,
            trm_usdcop=round(fx, 2) if fx is not None else fallback_fx,
            fuente="Yahoo Finance (en vivo)",
        )
    except Exception as exc:
        return MarketSnapshot(
            ticker=ticker.strip().upper(),
            precio_accion=fallback_price,
            trm_usdcop=fallback_fx,
            fuente="fallback (offline)",
            error=str(exc),
        )
