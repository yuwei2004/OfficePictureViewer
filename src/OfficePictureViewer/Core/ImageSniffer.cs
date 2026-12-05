using System;

namespace OfficePictureViewer
{
    /// <summary>按文件头魔数识别图片格式，不依赖扩展名。</summary>
    public static class ImageSniffer
    {
        public static string DetectExtension(byte[] bytes)
        {
            if (bytes == null || bytes.Length < 8) return null;

            if (bytes[0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47)
                return ".png";
            if (bytes[0] == 0xFF && bytes[1] == 0xD8)
                return ".jpg";
            if (bytes[0] == 0x47 && bytes[1] == 0x49 && bytes[2] == 0x46)
                return ".gif";
            if (bytes[0] == 0x42 && bytes[1] == 0x4D)
                return ".bmp";
            if (bytes[0] == 0x01 && bytes[1] == 0x00 && bytes[2] == 0x00 && bytes[3] == 0x00)
                return ".emf";
            if (bytes[0] == 0xD7 && bytes[1] == 0xCD && bytes[2] == 0xC6 && bytes[3] == 0x9A)
                return ".wmf";
            if (bytes[0] == 0x49 && bytes[1] == 0x49 && bytes[2] == 0x2A)
                return ".tif";
            return null;
        }
    }
}
