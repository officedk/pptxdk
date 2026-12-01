using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class DirectWrite
{
    // The CLR's _VtblGap slots omit unused methods while preserving the DirectWrite COM ABI.
    [ComImport, Guid("F3744D80-21F7-42EB-B35D-995BC72FC223"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteFactory6
    {
        void _VtblGap1_47();
        void GetSystemFontSet([MarshalAs(UnmanagedType.Bool)] bool includeDownloadableFonts, out IDWriteFontSet fonts);
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct FontProperty
    {
        public int Id;
        public string Value;
        public IntPtr Locale;
    }

    [ComImport, Guid("53585141-D9F8-4095-8321-D73CF6BD116B"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteFontSet
    {
        [PreserveSig] uint GetFontCount();
        void GetFontFaceReference(uint index, out IDWriteFontFaceReference face);
        void _VtblGap1_7();
        void GetMatchingFonts(ref FontProperty property, uint count, out IDWriteFontSet matches);
    }

    [ComImport, Guid("5E7FA7CA-DDE3-424C-89F0-9FCD6FED58CD"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteFontFaceReference
    {
        void CreateFontFace(out IDWriteFontFace3 face);
        void _VtblGap1_2();
        [PreserveSig] uint GetFontFaceIndex();
        [PreserveSig] uint GetSimulations();
        void GetFontFile(out IDWriteFontFile file);
    }

    [ComImport, Guid("D37D7598-09BE-4222-A236-2081341CC1F2"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteFontFace3
    {
        void _VtblGap1_34();
        [PreserveSig] uint GetWeight();
        void _VtblGap2_1();
        [PreserveSig] uint GetStyle();
    }

    [ComImport, Guid("739D886A-CEF5-47DC-8769-1A8B41BEBBB0"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteFontFile
    {
        void GetReferenceKey(out IntPtr key, out uint keySize);
        void GetLoader([MarshalAs(UnmanagedType.IUnknown)] out object loader);
    }

    [ComImport, Guid("B2D9F3EC-C9FE-4A11-A2EC-D86208F7C0A2"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IDWriteLocalFontFileLoader
    {
        void _VtblGap1_1();
        void GetFilePathLengthFromKey(IntPtr key, uint keySize, out uint length);
        void GetFilePathFromKey(IntPtr key, uint keySize,
            [Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder path, uint capacity);
    }

    [DllImport("dwrite.dll", PreserveSig = false)]
    static extern void DWriteCreateFactory(int type, ref Guid iid, out IDWriteFactory6 factory);

    public class Candidate
    {
        public bool Win32Family;
        public string Path;
        public uint Index;
    }

    public static IEnumerable<Candidate> Find(string family, uint weight, bool italic)
    {
        var iid = typeof(IDWriteFactory6).GUID;
        IDWriteFactory6 factory;
        DWriteCreateFactory(0, ref iid, out factory);
        IDWriteFontSet fonts;
        factory.GetSystemFontSet(false, out fonts);

        // Locale is null so both family models include their localized names.
        const int win32Family = 5, typographicFamily = 2;
        foreach (var id in new[] { win32Family, typographicFamily })
        {
            var property = new FontProperty { Id = id, Value = family };
            IDWriteFontSet matches;
            fonts.GetMatchingFonts(ref property, 1, out matches);
            for (uint i = 0; i < matches.GetFontCount(); i++)
            {
                IDWriteFontFaceReference face;
                matches.GetFontFaceReference(i, out face);
                if (face.GetSimulations() != 0) continue;
                IDWriteFontFace3 nativeFace;
                face.CreateFontFace(out nativeFace);
                if (nativeFace.GetWeight() != weight || (nativeFace.GetStyle() != 0) != italic) continue;
                IDWriteFontFile file;
                face.GetFontFile(out file);
                object loader;
                file.GetLoader(out loader);
                var local = loader as IDWriteLocalFontFileLoader;
                if (local == null) continue;
                IntPtr key;
                uint size, length;
                file.GetReferenceKey(out key, out size);
                local.GetFilePathLengthFromKey(key, size, out length);
                var path = new StringBuilder(checked((int)length + 1));
                local.GetFilePathFromKey(key, size, path, length + 1);
                GC.KeepAlive(file); // The reference key belongs to the file.
                yield return new Candidate {
                    Win32Family = id == win32Family,
                    Path = path.ToString(),
                    Index = face.GetFontFaceIndex()
                };
            }
        }
    }
}
