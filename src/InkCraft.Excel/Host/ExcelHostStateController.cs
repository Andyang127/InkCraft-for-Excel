using InkCraft.Core.Host;

namespace InkCraft.Excel.Host;

public sealed class ExcelHostStateController : IHostStateController
{
    private readonly dynamic _app;
    private bool _screenUpdatingDirty;
    private bool _enableEventsDirty;
    private bool _displayAlertsDirty;
    private bool _calculationDirty;
    private bool _prevScreenUpdating = true;
    private bool _prevEnableEvents = true;
    private bool _prevDisplayAlerts = true;
    private int _prevCalculation = -4105; // xlCalculationAutomatic

    public ExcelHostStateController(dynamic app)
    {
        _app = app;
    }

    public void Suspend()
    {
        _prevScreenUpdating = (bool)_app.ScreenUpdating;
        _app.ScreenUpdating = false;
        _screenUpdatingDirty = true;

        _prevEnableEvents = (bool)_app.EnableEvents;
        _app.EnableEvents = false;
        _enableEventsDirty = true;

        _prevDisplayAlerts = (bool)_app.DisplayAlerts;
        _app.DisplayAlerts = false;
        _displayAlertsDirty = true;

        _prevCalculation = (int)_app.Calculation;
        _app.Calculation = -4135; // xlCalculationManual
        _calculationDirty = true;
    }

    public void Restore()
    {
        if (_calculationDirty)
        {
            try { _app.Calculation = _prevCalculation; } catch { /* restore remaining properties */ }
            _calculationDirty = false;
        }
        if (_displayAlertsDirty)
        {
            try { _app.DisplayAlerts = _prevDisplayAlerts; } catch { /* restore remaining properties */ }
            _displayAlertsDirty = false;
        }
        if (_enableEventsDirty)
        {
            try { _app.EnableEvents = _prevEnableEvents; } catch { /* restore remaining properties */ }
            _enableEventsDirty = false;
        }
        if (_screenUpdatingDirty)
        {
            try { _app.ScreenUpdating = _prevScreenUpdating; } catch { /* ignore */ }
            _screenUpdatingDirty = false;
        }
    }
}
