import pytest

from mcp_sap_gui.controller import _sap_error_code


class FakeComError(Exception):
    """Mimic pywintypes.com_error without requiring SAP GUI."""

    def __init__(self, hresult, excepinfo, with_attr=True):
        super().__init__(hresult, "", excepinfo, None)

        if with_attr:
            self.hresult = hresult
            self.excepinfo = excepinfo


@pytest.mark.parametrize("with_attr", [True, False])
def test_find_by_id_error(with_attr):
    exc = FakeComError(
        -2147352567,
        (
            619,
            "SAP Frontend Server",
            "The control could not be found by id.",
            r"C:\SAP\sapfront.HLP",
            393215,
            0,
        ),
        with_attr=with_attr,
    )

    assert _sap_error_code(exc) == 619

@pytest.mark.parametrize(
    "excepinfo",
    [
        None,
        (),
        (619,),
        "619",
        ("619", "", "", "", 0, 0),
        (True, "", "", "", 0, 0),
    ],
)
def test_invalid_excepinfo(excepinfo):
    exc = FakeComError(-2147352567, excepinfo)

    assert _sap_error_code(exc) is None


def test_non_com_error():
    assert _sap_error_code(ValueError("619")) is None


def test_unrelated_hresult():
    exc = FakeComError(
        -2147417851,
        (619, "", "", "", 0, 0),
    )

    assert _sap_error_code(exc) is None


def test_other_sap_error_code():
    exc = FakeComError(
        -2147352567,
        (617, "", "", "", 0, 0),
    )

    assert _sap_error_code(exc) == 617
