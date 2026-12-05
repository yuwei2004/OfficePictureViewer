using System;
using System.Threading;
using System.Windows;

namespace OfficePictureViewer
{
    /// <summary>
    /// 从 Office 复制到剪贴板的 EnhMetaFileBits（EMF 字节数组）读取器，带短重试。
    /// 必须在 Office UI（STA）线程上调用——COM 事件回调天然满足。
    /// </summary>
    internal static class ClipboardBytes
    {
        public static byte[] GetEmf(int retries = 6, int delayMs = 50)
        {
            for (int i = 0; i < retries; i++)
            {
                try
                {
                    var data = Clipboard.GetDataObject();
                    if (data != null && data.GetDataPresent("EnhMetaFileBits"))
                        return data.GetData("EnhMetaFileBits") as byte[];
                }
                catch { /* 剪贴板被占用时重试 */ }
                Thread.Sleep(delayMs);
            }
            return null;
        }
    }
}
