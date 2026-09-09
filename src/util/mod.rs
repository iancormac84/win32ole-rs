use crate::{
    G_RUNNING_NANO,
    error::{OleError, Result},
};
use std::{marker::PhantomData, ptr};
use windows::{
    Win32::{
        combaseapi::{
            CLSIDFromProgID, CLSIDFromString, CO_MTA_USAGE_COOKIE, CoIncrementMTAUsage,
            CoInitializeEx, CoUninitialize,
        },
        oaidl::{ITypeInfo, ITypeLib, TYPEDESC},
        objbase::COINIT_MULTITHREADED,
        ole2::{OleInitialize, OleUninitialize},
        wtypes::{VARTYPE, VT_PTR, VT_SAFEARRAY},
    },
    core::{BSTR, GUID, HRESULT, HSTRING},
};

/// Initialize a new multithreaded apartment (MTA) runtime. This will ensure
/// that an MTA is running for the process. Every new thread will implicitly
/// be in the MTA unless a different apartment type is chosen (through [`init_apartment`])
///
/// This calls `CoIncrementMTAUsage`
///
/// This function only needs to be called once per process.
pub fn init_runtime() -> windows::core::Result<CO_MTA_USAGE_COOKIE> {
    unsafe { CoIncrementMTAUsage() }
}

thread_local!(static OLE_INITIALIZED: OleInitialized = {
    unsafe {
        let result = if *G_RUNNING_NANO {
            CoInitializeEx(None, COINIT_MULTITHREADED as u32)
        } else {
            OleInitialize(ptr::null_mut())
        };
        match result {
            HRESULT(0) | /*RPC_E_CHANGED_MODE*/ HRESULT(0x80010106) => {
                OleInitialized {
                    result: result.ok(),
                    _ptr: PhantomData,
                }
            },
            error => {
                let runtime_error = OleError::runtime(error, "failed: OLE initialization");
                panic!("{runtime_error}");
            }
        }
    }
});

/// RAII object that guards the fact that COM is initialized.
///
// We store a raw pointer because it's the only way at the moment to remove `Send`/`Sync` from the
// object.
struct OleInitialized {
    result: windows::core::Result<()>,
    _ptr: PhantomData<*mut ()>,
}

impl Drop for OleInitialized {
    #[inline]
    fn drop(&mut self) {
        if self.result.is_ok() {
            if *G_RUNNING_NANO {
                unsafe { CoUninitialize() };
            } else {
                unsafe { OleUninitialize() };
            }
        }
    }
}

/// Ensures that COM is initialized in this thread.
#[inline]
pub fn ole_initialized() {
    OLE_INITIALIZED.with(|_| {});
}

pub fn get_class_id<S: AsRef<str>>(s: S) -> Result<GUID> {
    let prog_id = s.as_ref();
    let prog_id = HSTRING::from(prog_id);

    unsafe {
        match CLSIDFromProgID(&prog_id) {
            Ok(guid) => Ok(guid),
            Err(_error) => match CLSIDFromString(&prog_id) {
                Ok(guid) => Ok(guid),
                Err(error) => Err(OleError::runtime(
                    error,
                    format!("unknown OLE server: `{}`", prog_id.display()),
                )
                .into()),
            },
        }
    }
}

pub fn ole_typedesc2val(
    typeinfo: &ITypeInfo,
    typedesc: &TYPEDESC,
    mut typedetails: Option<&mut Vec<String>>,
) -> String {
    let vt = typedesc.vt.0;
    let typestr = match vt {
        2 => "I2".into(),
        3 => "I4".into(),
        4 => "R4".into(),
        5 => "R8".into(),
        6 => "CY".into(),
        7 => "DATE".into(),
        8 => "BSTR".into(),
        11 => "BOOL".into(),
        12 => "VARIANT".into(),
        14 => "DECIMAL".into(),
        16 => "I1".into(),
        17 => "UI1".into(),
        18 => "UI2".into(),
        19 => "UI4".into(),
        20 => "I8".into(),
        21 => "UI8".into(),
        22 => "INT".into(),
        23 => "UINT".into(),
        24 => "VOID".into(),
        25 => "HRESULT".into(),
        26 => {
            let typestr: String = "PTR".into();
            if let Some(ref mut typedetails) = typedetails {
                typedetails.push(typestr);
            }
            return ole_ptrtype2val(typeinfo, typedesc, typedetails);
        }
        27 => {
            let typestr: String = "SAFEARRAY".into();
            if let Some(ref mut typedetails) = typedetails {
                typedetails.push(typestr);
            }
            return ole_ptrtype2val(typeinfo, typedesc, typedetails);
        }
        28 => "CARRAY".into(),
        29 => {
            let typestr: String = "USERDEFINED".into();
            if let Some(ref mut typedetails) = typedetails {
                typedetails.push(typestr.clone());
            }
            let str = ole_usertype2val(typeinfo, typedesc, typedetails);
            if let Some(str) = str {
                return str;
            }
            return typestr;
        }
        13 => "UNKNOWN".into(),
        9 => "DISPATCH".into(),
        10 => "ERROR".into(),
        31 => "LPWSTR".into(),
        30 => "LPSTR".into(),
        36 => "RECORD".into(),
        _ => {
            let typestr: String = "Unknown Type ".into();
            format!("{}{}", typestr, typedesc.vt.0)
        }
    };
    if let Some(typedetails) = typedetails {
        typedetails.push(typestr.clone());
    }
    typestr
}

pub fn ole_ptrtype2val(
    typeinfo: &ITypeInfo,
    typedesc: &TYPEDESC,
    typedetails: Option<&mut Vec<String>>,
) -> String {
    let mut type_ = "".into();

    if typedesc.vt == VARTYPE(VT_PTR as u16) || typedesc.vt == VARTYPE(VT_SAFEARRAY as u16) {
        type_ = ole_typedesc2val(
            typeinfo,
            unsafe { &*typedesc.Anonymous.lptdesc },
            typedetails,
        );
    }
    type_
}

pub fn ole_usertype2val(
    typeinfo: &ITypeInfo,
    typedesc: &TYPEDESC,
    typedetails: Option<&mut Vec<String>>,
) -> Option<String> {
    let result = unsafe { typeinfo.GetRefTypeInfo(typedesc.Anonymous.hreftype) };
    if result.is_err() {
        return None;
    }
    let reftypeinfo = result.unwrap();
    let mut bstrname = BSTR::default();
    let result = ole_docinfo_from_type(
        &reftypeinfo,
        &mut bstrname,
        ptr::null_mut(),
        ptr::null_mut(),
        ptr::null_mut(),
    );
    if result.is_err() {
        return None;
    }
    match String::try_from(bstrname) {
        Err(_) => return None,
        Ok(str) => {
            if let Some(typedetails) = typedetails {
                typedetails.push(str.clone());
            }
            Some(str)
        }
    }
}

pub(crate) fn ole_docinfo_from_type(
    typeinfo: &ITypeInfo,
    name: *mut BSTR,
    helpstr: *mut BSTR,
    helpcontext: *mut u32,
    helpfile: *mut BSTR,
) -> Result<()> {
    let mut typelib: Option<ITypeLib> = None;
    let mut index = 0;
    unsafe {
        typeinfo
            .GetContainingTypeLib(&mut typelib, &mut index)
            .ok()?
    };
    let typelib = typelib.unwrap();
    Ok(unsafe {
        typelib
            .GetDocumentation(index as i32, name, helpstr, helpcontext, helpfile)
            .ok()?
    })
}
