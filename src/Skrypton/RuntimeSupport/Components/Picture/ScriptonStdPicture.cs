using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The picture of LoadPicture (StdPicture - IPictureDisp): TypeName "Picture", the default property is Handle; Width and Height in HIMETRIC
    /// (0.01 mm). The file is read through the file system of the host and its header is decoded here (bitmap, GIF, JPEG, icon, cursor, metafile),
    /// so it works on every platform - Handle identifies the picture, it is not a handle of the graphics system (a script cannot use one).
    /// See also "VBScript in a Nutshell" (O'Reilly), LoadPicture Function: https://www.oreilly.com/library/view/vbscript-in-a/1565927206/re128.html
    /// </summary>
    [SourceClassName("Picture")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Handle")]
    internal sealed class ScriptonStdPicture : ScriptonIReflectOnClrType
    {
        // PICTYPE_BITMAP, PICTYPE_METAFILE, PICTYPE_ICON, PICTYPE_ENHMETAFILE
        private const short PictureTypeBitmap = 1;
        private const short PictureTypeMetafile = 2;
        private const short PictureTypeIcon = 3;
        private const short PictureTypeEnhancedMetafile = 4;

        private const int PathNotFound = 76;
        private const int FileNameOrClassNameNotFound = 432;
        private const int InvalidPicture = 481;

        private static int _lastHandle;

        private ScriptonStdPicture(short type, int width, int height) : base(typeof(ScriptonStdPicture))
        {
            Type = type;
            Width = width;
            Height = height;
            Handle = Interlocked.Increment(ref _lastHandle);
        }

        [DispId(0)]
        [IsDefault]
        public int Handle { get; }

        [DispId(2)]
        public int hPal { get; } // no palette (0)

        [DispId(3)]
        public short Type { get; }

        [DispId(4)]
        public int Width { get; }

        [DispId(5)]
        public int Height { get; }

        /// <summary>
        /// LoadPicture(picturename) - the errors of Windows VBScript: "" 76 Path not found, a file that does not exist 432 File name or class name not
        /// found during Automation operation, a file that is not a picture 481 Invalid picture
        /// </summary>
        internal static ScriptonStdPicture Load(IHostFileSystemHostService fileSystem, string fileName)
        {
            if (fileSystem == null)
                throw new ArgumentNullException(nameof(fileSystem));
            if (string.IsNullOrEmpty(fileName))
                throw new CustomException(PathNotFound, "", "");
            if (!fileSystem.FileExists(fileName))
                throw new CustomException(FileNameOrClassNameNotFound, "", "");
            byte[] header = new byte[64 * 1024];
            int length;
            using (StreamReader reader = fileSystem.OpenTextFileRead(fileName))
            {
                length = ReadUpTo(reader.BaseStream, header);
            }
            return TryDecode(header, length, out short type, out int width, out int height)
                ? new ScriptonStdPicture(type, width, height)
                : throw new CustomException(InvalidPicture, "", "");
        }

        private static int ReadUpTo(Stream stream, byte[] buffer)
        {
            int total = 0;
            int read;
            while ((total < buffer.Length) && ((read = stream.Read(buffer, total, buffer.Length - total)) > 0))
                total += read;
            return total;
        }

        private static bool TryDecode(byte[] data, int length, out short type, out int width, out int height)
        {
            type = PictureTypeBitmap;
            width = 0;
            height = 0;
            if ((length >= 26) && (data[0] == 'B') && (data[1] == 'M'))
            {
                // BITMAPFILEHEADER + BITMAPCOREHEADER (12 bytes: 16-bit sizes) or BITMAPINFOHEADER and later (32-bit sizes, a negative height: top-down)
                int headerSize = Int32(data, 14);
                int pixelWidth = (headerSize == 12) ? UInt16(data, 18) : Int32(data, 18);
                int pixelHeight = (headerSize == 12) ? UInt16(data, 20) : Math.Abs(Int32(data, 22));
                return Pixels(pixelWidth, pixelHeight, out width, out height);
            }
            if ((length >= 10) && (data[0] == 'G') && (data[1] == 'I') && (data[2] == 'F') && (data[3] == '8'))
                return Pixels(UInt16(data, 6), UInt16(data, 8), out width, out height);
            if ((length >= 4) && (data[0] == 0xFF) && (data[1] == 0xD8))
                return TryDecodeJpeg(data, length, out width, out height);
            if ((length >= 22) && (data[0] == 0) && (data[1] == 0) && ((data[2] == 1) || (data[2] == 2)) && (data[3] == 0) && (UInt16(data, 4) > 0))
            {
                // ICONDIR / cursor: one image - its size; more images - the one of the system icon size (32 pixels) or the nearest to it, as OLE
                // (verified with cscript) - a size of 0 is 256 pixels
                type = PictureTypeIcon;
                int count = UInt16(data, 4);
                int best = 0;
                for (int image = 1; (image < count) && (6 + (16 * image) + 1 < length); image++)
                {
                    if (Math.Abs(IconSize(data, image) - SystemIconSize) < Math.Abs(IconSize(data, best) - SystemIconSize))
                        best = image;
                }
                int size = IconSize(data, best);
                int entryHeight = (data[6 + (16 * best) + 1] == 0) ? 256 : data[6 + (16 * best) + 1];
                return Pixels(size, entryHeight, out width, out height);
            }
            if ((length >= 22) && (UInt32(data, 0) == 0x9AC6CDD7))
            {
                // placeable metafile: the bounding box in units of the metafile, "inch" units per inch
                type = PictureTypeMetafile;
                int unitsPerInch = UInt16(data, 14);
                if (unitsPerInch == 0)
                    return false;
                width = (int)Math.Round((Int16(data, 10) - Int16(data, 6)) * 2540.0 / unitsPerInch, MidpointRounding.AwayFromZero);
                height = (int)Math.Round((Int16(data, 12) - Int16(data, 8)) * 2540.0 / unitsPerInch, MidpointRounding.AwayFromZero);
                return true;
            }
            if ((length >= 44) && (UInt32(data, 0) == 1) && (UInt32(data, 40) == 0x464D4520))
            {
                // enhanced metafile: rclFrame in 0.01 mm - HIMETRIC
                type = PictureTypeEnhancedMetafile;
                width = Int32(data, 32) - Int32(data, 24);
                height = Int32(data, 36) - Int32(data, 28);
                return true;
            }
            return false; // eg. PNG, TIFF: not a picture for OLE (481 Invalid picture)
        }

        private static bool TryDecodeJpeg(byte[] data, int length, out int width, out int height)
        {
            width = 0;
            height = 0;
            int index = 2;
            while (index + 9 < length)
            {
                if (data[index] != 0xFF)
                    return false;
                byte marker = data[index + 1];
                if ((marker >= 0xC0) && (marker <= 0xCF) && (marker != 0xC4) && (marker != 0xC8) && (marker != 0xCC))
                    return Pixels((data[index + 7] << 8) | data[index + 8], (data[index + 5] << 8) | data[index + 6], out width, out height); // SOFn
                index += 2 + ((data[index + 2] << 8) | data[index + 3]);
            }
            return false;
        }

        /// <summary>
        /// The size in pixels in HIMETRIC (0.01 mm) at 96 dots per inch
        /// </summary>
        private static bool Pixels(int pixelWidth, int pixelHeight, out int width, out int height)
        {
            width = (int)Math.Round(pixelWidth * 2540.0 / 96, MidpointRounding.AwayFromZero);
            height = (int)Math.Round(pixelHeight * 2540.0 / 96, MidpointRounding.AwayFromZero);
            return (pixelWidth > 0) && (pixelHeight > 0);
        }

        private const int SystemIconSize = 32;

        private static int IconSize(byte[] data, int image) => (data[6 + (16 * image)] == 0) ? 256 : data[6 + (16 * image)];

        private static int UInt16(byte[] data, int index) => data[index] | (data[index + 1] << 8);

        private static short Int16(byte[] data, int index) => unchecked((short)UInt16(data, index));

        private static int Int32(byte[] data, int index) => data[index] | (data[index + 1] << 8) | (data[index + 2] << 16) | (data[index + 3] << 24);

        private static uint UInt32(byte[] data, int index) => unchecked((uint)Int32(data, index));
    }
}
