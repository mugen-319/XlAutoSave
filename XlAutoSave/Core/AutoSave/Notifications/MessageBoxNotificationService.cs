using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace XlAutoSave.Core.AutoSave.Notifications
{
    public class MessageBoxNotificationService : IAutoSaveNotificationService
    {
        public void NotifyFailure(AutoSaveFailedEventArgs args)
        {
            try
            {
                MessageBox.Show(
                    $"自動保存に失敗しました。{System.Environment.NewLine}" +
                    $"ブック: {args.Workbook?.Name ?? "(不明)"}{System.Environment.NewLine}" +
                    $"詳細: {args.Exception.Message}",
                    "自動保存エラー",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            catch
            {
                // 通知の失敗は握りつぶす
            }
        }
    }
}
