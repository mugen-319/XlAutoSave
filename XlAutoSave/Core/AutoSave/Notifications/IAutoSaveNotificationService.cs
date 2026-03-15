using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace XlAutoSave.Core.AutoSave.Notifications
{
    public interface IAutoSaveNotificationService
    {
        void NotifyFailure(AutoSaveFailedEventArgs args);
    }
}
