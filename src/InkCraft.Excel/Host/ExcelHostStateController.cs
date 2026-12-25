using InkCraft.Core.Host;

namespace InkCraft.Excel.Host;

public sealed class ExcelHostStateController : IHostStateController
{
    private readonly dynamic _app;
    private bool _prevScreenUpdating = true;
    private bool _prevEnableEvents = true;
    private bool _prevDisplayAlerts = true;
    private int _prevCalculation = -4105; // xlCalculationAutomatic
    private bool _captured;

    public ExcelHostStateController(dynamic app)
    {
        _app = app;
    }

    public void Suspend()
    {
        _prevScreenUpdating = (bool)_app.ScreenUpdating;
        _prevEnableEvents = (bool)_app.EnableEvents;
        _prevDisplayAlerts = (bool)_app.DisplayAlerts;
        _prevCalculation = (int)_app.Calculation;
        _captured = true;

        _app.ScreenUpdating = false;
        _app.EnableEvents = false;
        _app.DisplayAlerts = false;
        _app.Calculation = -4135; // xlCalculationManual
    }

    public void Restore()
    {
        if (!_captured)
        {
            return;
        }

        _app.Calculation = _prevCalculation;
        _app.DisplayAlerts = _prevDisplayAlerts;
        _app.EnableEvents = _prevEnableEvents;
        _app.ScreenUpdating = _prevScreenUpdating;
        _captured = false;
    }
}
