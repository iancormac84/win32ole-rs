pub mod guards;

use crate::{
    G_RUNNING_NANO,
    error::{OleError, Result},
};
use std::{marker::PhantomData, ptr};
use windows::{
    Win32::System::{
        Com::*,
        Ole::{OleInitialize, OleUninitialize},
        Variant::*,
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
            CoInitializeEx(None, COINIT_MULTITHREADED)
        } else {
            HRESULT::from(OleInitialize(None))
        };
        match result {
            HRESULT(0) | /*RPC_E_CHANGED_MODE*/ HRESULT(-2147417850) => {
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
    let prog_id = HSTRING::from(s.as_ref());

    unsafe {
        match CLSIDFromProgID(&prog_id) {
            Ok(guid) => Ok(guid),
            Err(_) => CLSIDFromString(&prog_id).map_err(|error| {
                OleError::runtime(error, format!("unknown OLE server: `{}`", prog_id.display()))
                    .into()
            }),
        }
    }
}

pub fn ole_typedesc2val(
    typeinfo: &ITypeInfo,
    typedesc: &TYPEDESC,
    mut typedetails: Option<&mut Vec<String>>,
) -> String {
    let typestr = match typedesc.vt {
        VT_I2 => "I2".into(),
        VT_I4 => "I4".into(),
        VT_R4 => "R4".into(),
        VT_R8 => "R8".into(),
        VT_CY => "CY".into(),
        VT_DATE => "DATE".into(),
        VT_BSTR => "BSTR".into(),
        VT_BOOL => "BOOL".into(),
        VT_VARIANT => "VARIANT".into(),
        VT_DECIMAL => "DECIMAL".into(),
        VT_I1 => "I1".into(),
        VT_UI1 => "UI1".into(),
        VT_UI2 => "UI2".into(),
        VT_UI4 => "UI4".into(),
        VT_I8 => "I8".into(),
        VT_UI8 => "UI8".into(),
        VT_INT => "INT".into(),
        VT_UINT => "UINT".into(),
        VT_VOID => "VOID".into(),
        VT_HRESULT => "HRESULT".into(),
        VT_PTR => {
            if let Some(ref mut details) = typedetails {
                details.push("PTR".into());
            }
            return ole_ptrtype2val(typeinfo, typedesc, typedetails);
        }
        VT_SAFEARRAY => {
            if let Some(ref mut details) = typedetails {
                details.push("SAFEARRAY".into());
            }
            return ole_ptrtype2val(typeinfo, typedesc, typedetails);
        }
        VT_CARRAY => "CARRAY".into(),
        VT_USERDEFINED => {
            let typestr: String = "USERDEFINED".into();
            if let Some(ref mut details) = typedetails {
                details.push(typestr.clone());
            }
            return ole_usertype2val(typeinfo, typedesc, typedetails).unwrap_or(typestr);
        }
        VT_UNKNOWN => "UNKNOWN".into(),
        VT_DISPATCH => "DISPATCH".into(),
        VT_ERROR => "ERROR".into(),
        VT_LPWSTR => "LPWSTR".into(),
        VT_LPSTR => "LPSTR".into(),
        VT_RECORD => "RECORD".into(),
        vt => format!("Unknown Type {}", vt.0),
    };
    if let Some(details) = typedetails {
        details.push(typestr.clone());
    }
    typestr
}

pub fn ole_ptrtype2val(
    typeinfo: &ITypeInfo,
    typedesc: &TYPEDESC,
    typedetails: Option<&mut Vec<String>>,
) -> String {
    let mut type_ = "".into();

    if typedesc.vt == VT_PTR || typedesc.vt == VT_SAFEARRAY {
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
    let reftypeinfo = unsafe { typeinfo.GetRefTypeInfo(typedesc.Anonymous.hreftype).ok()? };
    let mut bstrname = BSTR::default();
    ole_docinfo_from_type(
        &reftypeinfo,
        Some(&mut bstrname),
        None,
        ptr::null_mut(),
        None,
    )
    .ok()?;
    let name = String::try_from(bstrname).ok()?;
    if let Some(details) = typedetails {
        details.push(name.clone());
    }
    Some(name)
}

pub(crate) fn ole_docinfo_from_type(
    typeinfo: &ITypeInfo,
    name: Option<*mut BSTR>,
    helpstr: Option<*mut BSTR>,
    helpcontext: *mut u32,
    helpfile: Option<*mut BSTR>,
) -> Result<()> {
    let mut typelib: Option<ITypeLib> = None;
    let mut index = 0;
    unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut index)? };
    let typelib = typelib.unwrap();
    unsafe {
        typelib.GetDocumentation(index as i32, name, helpstr, helpcontext, helpfile)?;
    }
    Ok(())
}
