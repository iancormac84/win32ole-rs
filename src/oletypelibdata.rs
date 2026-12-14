use std::{
    ffi::OsString,
    iter::zip,
    os::windows::ffi::OsStringExt,
    path::PathBuf,
    ptr,
};

use crate::{
    OleTypeData,
    error::{Error, OleError, Result},
    oledata::reg_get_val,
    types::{OleClassNames, TypeInfos},
    util::guards::TLibAttrGuard,
};
use windows::{
    Win32::{
        Globalization::GetUserDefaultLCID,
        System::{Com::*, Environment::ExpandEnvironmentStringsW, Ole::*},
    },
    core::{BSTR, GUID, HRESULT, HSTRING},
};
use windows_registry::{CLASSES_ROOT, Key};

fn atof(s: &str) -> f64 {
    s.trim().parse::<f64>().unwrap_or(0.0)
}

pub struct OleTypeLibData {
    typelib: ITypeLib,
    name: String,
    tlib_attr: TLibAttrGuard,
}

impl OleTypeLibData {
    fn open_with_version(typelib_str: &str, version_args: [&str; 3]) -> Result<OleTypeLibData> {
        crate::ole_initialized();
        if let Ok(data) = oletypelib_search_registry(typelib_str)
            .or_else(|_| oletypelib_search_registry2(version_args))
        {
            return Ok(data);
        }
        let typelib_hstring = HSTRING::from(typelib_str);
        let typelib = unsafe { LoadTypeLibEx(&typelib_hstring, REGKIND_NONE) }
            .map_err(|_| Error::Custom(format!("type library `{typelib_str}` not found")))?;
        let name = name_from_typelib(&typelib).unwrap_or_default();
        OleTypeLibData::make(typelib, name)
    }
    pub fn open<S: AsRef<str>>(typelib_str: S) -> Result<OleTypeLibData> {
        Self::new1(typelib_str)
    }
    pub fn open_version<S: AsRef<str>>(typelib_str: S, major: u16, minor: u16) -> Result<OleTypeLibData> {
        let s = typelib_str.as_ref();
        Self::open_with_version(s, [s, &major.to_string(), &minor.to_string()])
    }
    pub fn new1<S: AsRef<str>>(typelib_str: S) -> Result<OleTypeLibData> {
        let s = typelib_str.as_ref();
        Self::open_with_version(s, [s, "", ""])
    }
    pub fn new2<S: AsRef<str>>(typelib_str: S, version: f64) -> Result<OleTypeLibData> {
        let s = typelib_str.as_ref();
        let version_str = version.to_string();
        Self::open_with_version(s, [s, &version_str, ""])
    }
    pub fn new3<S: AsRef<str>>(typelib_str: S, major: S, minor: S) -> Result<OleTypeLibData> {
        let s = typelib_str.as_ref();
        Self::open_with_version(s, [s, major.as_ref(), minor.as_ref()])
    }
    pub fn make<S: AsRef<str>>(typelib: ITypeLib, name: S) -> Result<OleTypeLibData> {
        let tlib_attr = TLibAttrGuard::new(typelib.clone())?;
        Ok(OleTypeLibData {
            typelib,
            name: name.as_ref().to_string(),
            tlib_attr,
        })
    }
    pub fn guid(&self) -> GUID {
        self.tlib_attr.guid
    }
    pub fn name(&self) -> &str {
        &self.name
    }
    pub fn library_name(&self) -> Result<String> {
        library_name_from_typelib(&self.typelib)
    }
    pub fn version(&self) -> Result<f64> {
        let major = self.tlib_attr.wMajorVerNum;
        let minor = self.tlib_attr.wMinorVerNum;
        Ok(format!("{major}.{minor}").parse()?)
    }
    pub fn major_version(&self) -> u16 {
        self.tlib_attr.wMajorVerNum
    }
    pub fn minor_version(&self) -> u16 {
        self.tlib_attr.wMinorVerNum
    }
    pub fn path(&self) -> Result<PathBuf> {
        let result = unsafe {
            QueryPathOfRegTypeLib(
                &self.guid(),
                self.major_version(),
                self.minor_version(),
                GetUserDefaultLCID(),
            )
        };
        if let Err(error) = result {
            return Err(OleError::runtime(error, "failed to QueryPathOfRegTypeTypeLib").into());
        }

        let bstr = result.unwrap();
        Ok(OsString::from_wide(&bstr).into())
    }
    pub fn visible(&self) -> bool {
        let lib_flags = self.lib_flags();

        lib_flags & (LIBFLAG_FRESTRICTED.0 | LIBFLAG_FHIDDEN.0) as u16 == 0
    }
    pub fn ole_types(&self) -> Vec<Result<OleTypeData>> {
        ole_types_from_typelib(&self.typelib)
    }
    pub fn lib_flags(&self) -> u16 {
        self.tlib_attr.wLibFlags
    }
    pub fn lcid(&self) -> u32 {
        self.tlib_attr.lcid
    }
    pub fn syskind(&self) -> SYSKIND {
        self.tlib_attr.syskind
    }
    pub fn num_type_entries(&self) -> u32 {
        unsafe { self.typelib.GetTypeInfoCount() }
    }
}

impl TryFrom<&ITypeInfo> for OleTypeLibData {
    type Error = Error;

    fn try_from(typeinfo: &ITypeInfo) -> Result<OleTypeLibData> {
        let mut typelib = None;
        let mut index = 0;
        unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut index) }?;
        let typelib = typelib.unwrap();
        let name = library_name_from_typelib(&typelib)?;
        OleTypeLibData::make(typelib, name)
    }
}

fn typelib_file_from_typelib<P: AsRef<str>>(ole: P) -> Result<PathBuf> {
    let htypelib = CLASSES_ROOT.open("TypeLib")?;
    let mut found = false;
    let mut file = None;

    let clsid_iter = htypelib.keys()?;
    for clsid in clsid_iter {
        if found {
            break;
        }

        let hclsid = htypelib.open(clsid);
        if let Ok(hclsid) = hclsid {
            let mut fver = 0f64;

            let version_iter = hclsid.keys()?;
            for version in version_iter {
                if found {
                    break;
                }
                let hversion = hclsid.open(&version);
                if hversion.is_err() || fver > atof(&version) {
                    continue;
                }
                let hversion = hversion?;
                fver = atof(&version);
                let typelib = unsafe { reg_get_val(&hversion, None) };
                if typelib.is_err() {
                    continue;
                } else {
                    let typelib = typelib?;
                    let ole = ole.as_ref();
                    if typelib == ole {
                        let lang_iter = hversion.keys()?;
                        for lang in lang_iter {
                            if found {
                                break;
                            }
                            let hlang = hversion.open(lang);
                            if let Ok(hlang) = hlang {
                                file = reg_get_typelib_file_path(hlang);
                                if let Some(ref file) = file {
                                    found = file.is_ok();
                                }
                            }
                        }
                    }
                }
            }
        } else {
            continue;
        }
    }
    file.unwrap_or_else(|| {
        Err(Error::Custom(format!(
            "type library `{}` not found in registry",
            ole.as_ref()
        )))
    })
}

fn reg_get_typelib_file_path(key: Key) -> Option<Result<PathBuf>> {
    ["win64", "win32", "win16"].iter().find_map(|arch| {
        let subkey = key.open(arch).ok()?;
        let path = unsafe { reg_get_val(&subkey, None).ok()? };
        Some(Ok(PathBuf::from(path)))
    })
}

fn typelib_file_from_clsid<P: AsRef<str>>(ole: P) -> Result<PathBuf> {
    let hroot = CLASSES_ROOT.open("CLSID")?;

    let hclsid = hroot.open(ole)?;
    let htypelib = hclsid.open("InprocServer32");
    let typelib = if let Ok(htypelib) = htypelib {
        htypelib.get_string("")
    } else {
        hclsid.get_string("InprocServer32")
    };
    match typelib {
        Ok(typelib) => {
            let typelib_hstring = HSTRING::from(&typelib);
            let ret = unsafe { ExpandEnvironmentStringsW(&typelib_hstring, None) };
            if ret == 0 {
                Err(windows::core::Error::from_thread().into())
            } else {
                let mut buf = vec![0u16; ret as usize];
                let written = unsafe { ExpandEnvironmentStringsW(&typelib_hstring, Some(&mut buf)) };
                if written == 0 {
                    return Err(windows::core::Error::from_thread().into());
                }
                let len = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
                Ok(PathBuf::from(String::from_utf16_lossy(&buf[..len])))
            }
        }
        Err(error) => Err(error.into()),
    }
}

pub(crate) fn typelib_file<P: AsRef<str>>(ole: P) -> Result<PathBuf> {
    let file = typelib_file_from_clsid(&ole);
    match file {
        Ok(file) => Ok(file),
        Err(_) => typelib_file_from_typelib(&ole),
    }
}

pub fn oletypelib_path(guid: &str, version: &str) -> Option<Result<PathBuf>> {
    let key = format!(r"TypeLib\{guid}\{version}");
    let hkey = CLASSES_ROOT.open(key);
    if let Ok(hkey) = hkey {
        match hkey.keys() {
            Ok(mut lang_iter) => loop {
                match lang_iter.next() {
                    None => {
                        break None;
                    }
                    Some(lang) => {
                        let hlang = hkey.open(lang);
                        if let Ok(hlang) = hlang {
                            return reg_get_typelib_file_path(hlang);
                        }
                    }
                }
            },
            Err(error) => Some(Err(error.into())),
        }
    } else {
        None
    }
}

pub fn oletypelib_from_guid(guid: &str, version: &str) -> Result<ITypeLib> {
    let path = oletypelib_path(guid, version);
    let Some(path) = path else {
        return Err(windows::core::Error::from_hresult(HRESULT(
            /* E_UNEXPECTED */ -2147418113,
        ))
        .into());
    };
    let path = path?;
    let path_hstring = HSTRING::from(path.as_path());
    let typelib = unsafe { LoadTypeLibEx(&path_hstring, REGKIND_NONE) };
    match typelib {
        Err(err) => Err(Error::Windows(err)),
        Ok(typelib) => Ok(typelib),
    }
}

fn oletypelib_search_registry<S: AsRef<str>>(typelib_str: S) -> Result<OleTypeLibData> {
    let typelib_str = typelib_str.as_ref();
    let mut found = false;
    let mut maybe_oletypelibdata = None;

    let htypelib = CLASSES_ROOT.open("TypeLib")?;

    let guid_iter = htypelib.keys()?;
    for guid in guid_iter {
        if found {
            break;
        }
        let hguid = htypelib.open(&guid);
        let Ok(hguid) = hguid else {
            continue;
        };
        let version_iter = hguid.keys()?;
        for version in version_iter {
            if found {
                break;
            }
            let hversion = hguid.open(&version);
            let Ok(hversion) = hversion else {
                continue;
            };
            let tlib = unsafe { reg_get_val(&hversion, None) };
            let Ok(tlib) = tlib else {
                continue;
            };

            if typelib_str == tlib {
                let typelib = oletypelib_from_guid(&guid, &version);
                if let Ok(typelib) = typelib {
                    let name = name_from_typelib(&typelib).unwrap_or_default();
                    maybe_oletypelibdata = Some(OleTypeLibData::make(typelib, name)?);
                    found = true;
                }
            }
        }
    }
    if let Some(typelibdata) = maybe_oletypelibdata {
        Ok(typelibdata)
    } else {
        Err(Error::Custom(format!(
            "type library `{typelib_str}` was not found",
        )))
    }
}

fn oletypelib_search_registry2(args: [&str; 3]) -> Result<OleTypeLibData> {
    let mut maybe_oletypelibdata = None;
    let guid = args[0];
    let version_str = make_version_str(args[1], args[2]);

    let htypelib = CLASSES_ROOT.open("TypeLib")?;

    let hguid = htypelib.open(guid)?;

    let mut typelib_str = String::new();
    let mut version = String::new();
    if let Some(ref version_str) = version_str {
        let hversion = hguid.open(version_str);
        if let Ok(hversion) = hversion {
            let tlib = unsafe { reg_get_val(&hversion, None) };
            if let Ok(tlib) = tlib {
                typelib_str = tlib;
                version = version_str.to_string();
            }
        }
    } else {
        let mut fver = 0.0;
        let ver_iter = hguid.keys()?;
        for ver in ver_iter {
            let hversion = hguid.open(&ver);
            let Ok(hversion) = hversion else {
                continue;
            };
            let tlib = unsafe { reg_get_val(&hversion, None) };
            let Ok(tlib) = tlib else {
                continue;
            };

            if fver < atof(&ver) {
                fver = atof(&ver);
                version = ver;
                typelib_str = tlib;
            }
        }
    }
    if !typelib_str.is_empty() {
let typelib = oletypelib_from_guid(guid, &version);
if let Ok(typelib) = typelib {
let name = name_from_typelib(&typelib).unwrap_or_default();
maybe_oletypelibdata = Some(OleTypeLibData::make(typelib, name)?);
}
}
    if let Some(typelibdata) = maybe_oletypelibdata {
        Ok(typelibdata)
    } else {
        let ver_desc = if let Some(version_str) = version_str {
            format!("version {version_str}")
        } else {
            "".to_string()
        };
        Err(Error::Custom(format!(
            "type library `{typelib_str}` {ver_desc} was not found"
        )))
    }
}

fn make_version_str(major: &str, minor: &str) -> Option<String> {
    if major.is_empty() {
        return None;
    }
    let mut version_str = major.to_string();
    if !minor.is_empty() {
        version_str.push('.');
        version_str.push_str(minor);
    }
    Some(version_str)
}

fn name_from_typelib(typelib: &ITypeLib) -> Result<String> {
    let mut bstrname = BSTR::default();
    unsafe { typelib.GetDocumentation(-1, None, Some(&mut bstrname), ptr::null_mut(), None) }?;
    Ok(String::try_from(bstrname)?)
}

fn library_name_from_typelib(typelib: &ITypeLib) -> Result<String> {
    let mut bstrname = BSTR::default();
    unsafe { typelib.GetDocumentation(-1, Some(&mut bstrname), None, ptr::null_mut(), None) }?;
    Ok(String::try_from(bstrname)?)
}

fn ole_types_from_typelib(typelib: &ITypeLib) -> Vec<Result<OleTypeData>> {
    let ole_class_names = OleClassNames::from(typelib);
    let typeinfos = TypeInfos::from(typelib);
    let iter_pair = zip(ole_class_names, typeinfos);
    let mut classes = vec![];
    for (ole_class_name, typeinfo) in iter_pair {
        let Ok(ole_class_name) = ole_class_name else {
            continue;
        };
        let Ok(typeinfo) = typeinfo else {
            continue;
        };
        let oletype = OleTypeData::make(typeinfo, ole_class_name);
        classes.push(oletype);
    }
    classes
}

#[cfg(test)]
mod tests {
    #[test]
    fn test_initialize_with_reg_expand_sz() {
        let tlib = super::OleTypeLibData::new1("Disk Management Snap-In Object Library");
        assert!(tlib.is_ok());
    }

    #[test]
    fn test_various1() {
        let tlib = super::OleTypeLibData::new1("Microsoft Excel 16.0 Object Library");
        assert!(tlib.is_ok());
        let tlib = tlib.unwrap();
        assert_eq!(tlib.name(), "Microsoft Excel 16.0 Object Library");
    }

    #[test]
    fn test_various2() {
        let tlib = super::OleTypeLibData::new1("{00020813-0000-0000-C000-000000000046}");
        assert!(tlib.is_ok());
        let tlib = tlib.unwrap();
        assert_eq!(tlib.name(), "Microsoft Excel 16.0 Object Library");
    }

    #[test]
    fn test_various3() {
        let tlib = super::OleTypeLibData::new2("{00020813-0000-0000-C000-000000000046}", 1.9);
        assert!(tlib.is_ok());
        let tlib = tlib.unwrap();
        assert_eq!(tlib.name(), "Microsoft Excel 16.0 Object Library");
    }

    #[test]
    fn test_various4() {
        let tlib = super::OleTypeLibData::new3("{00020813-0000-0000-C000-000000000046}", "1", "9");
        assert!(tlib.is_ok());
        let tlib = tlib.unwrap();
        assert_eq!(tlib.name(), "Microsoft Excel 16.0 Object Library");
    }

    #[test]
    fn test_various5() {
        let tlib = super::OleTypeLibData::new1("C:\\Windows\\SYSTEM32\\SHELL32.DLL");
        assert!(tlib.is_ok());
        let tlib = tlib.unwrap();
        assert_eq!(tlib.name(), "Microsoft Shell Controls And Automation");
        assert!(tlib.visible());
    }

    #[test]
    fn test_atof_and_missing_typelib() {
        assert_eq!(super::atof("1.9"), 1.9);
        assert_eq!(super::atof("1.5e2"), 150.0);
        assert_eq!(super::atof(""), 0.0);
        assert_eq!(super::atof("."), 0.0);
        assert!(super::OleTypeLibData::new1("NonExistent.TypeLib.999").is_err());
    }
}
