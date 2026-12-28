"""Water density used by the check scripts: the documented equation in plain Python (README, 'Native model equations'), not copied from the sheet."""


def rho(X, whp=None, t=None, tvd=None):
    """lb/ft3. X = Wells row; whp = IWHP (psig); t = temperature (default Wells!WHT); tvd = depth for the mean pressure (default mid-perf)."""
    s, T = X["SAL_PPM"] / 1e4, X["WHT"] if t is None else t
    std = 62.368 + .438603 * s + .00160074 * s * s                       # McCain, 60 degF, 0 psig
    ft = 1 - (T - 60) * (1.14e-4 + 3.2e-6 * s + 1e-6 * (T - 60))         # thermal expansion
    fp = 1 + 3e-6 * ((whp or 0) + .217 * (tvd or X["TVD_PERF"]))         # compressibility at IWHP + half the head
    return std * ft * fp
