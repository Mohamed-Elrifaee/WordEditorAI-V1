using System;
using System.Windows.Forms;

namespace WordAiAddin.Utilities;

public static class UiThreadHelpers
{
    public static void Invoke(Control control, Action action)
    {
        if (control == null)
        {
            throw new ArgumentNullException(nameof(control));
        }

        if (action == null)
        {
            throw new ArgumentNullException(nameof(action));
        }

        if (control.InvokeRequired)
        {
            control.Invoke(action);
            return;
        }

        action();
    }

    public static T Invoke<T>(Control control, Func<T> action)
    {
        if (control == null)
        {
            throw new ArgumentNullException(nameof(control));
        }

        if (action == null)
        {
            throw new ArgumentNullException(nameof(action));
        }

        if (control.InvokeRequired)
        {
            return (T)control.Invoke(action);
        }

        return action();
    }
}
