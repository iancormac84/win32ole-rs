use std::{collections::HashMap, ptr, sync::Mutex};

use windows::{
    Win32::{
        Foundation::{DISP_E_BADINDEX, E_NOINTERFACE},
        Globalization::GetUserDefaultLCID,
        System::{
            Com::{
                DISPATCH_FLAGS, DISPPARAMS, EXCEPINFO, IConnectionPoint, IConnectionPointContainer,
                IDispatch, IDispatch_Impl, IMPLTYPEFLAG_FDEFAULT, IMPLTYPEFLAG_FSOURCE,
                IMPLTYPEFLAGS, ITypeInfo, TKIND_COCLASS, TYPEATTR,
            },
            Ole::{GUIDKIND_DEFAULT_SOURCE_DISP_IID, IProvideClassInfo, IProvideClassInfo2},
            Variant::{VARIANT, VariantClear},
        },
        UI::WindowsAndMessaging::{
            DispatchMessageW, MSG, PM_REMOVE, PeekMessageW, TranslateMessage,
        },
    },
    core::{BSTR, GUID, IUnknown, Interface, implement},
};

use crate::{
    OleData,
    error::Result,
    util::guards::{FuncDescGuard, TypeAttrGuard},
    variant::OleVariant,
};

pub type EventCallback = Box<dyn FnMut(&str, &[OleVariant]) -> OleVariant + Send>;

#[implement(IDispatch)]
pub struct IEventSinkObject {
    dispid_names: HashMap<i32, String>,
    handler: Mutex<EventCallback>,
}

#[allow(clippy::not_unsafe_ptr_arg_deref)]
impl IDispatch_Impl for IEventSinkObject_Impl {
    fn GetTypeInfoCount(&self) -> windows::core::Result<u32> {
        Ok(0)
    }

    fn GetTypeInfo(&self, _itinfo: u32, _lcid: u32) -> windows::core::Result<ITypeInfo> {
        Err(DISP_E_BADINDEX.into())
    }

    fn GetIDsOfNames(
        &self,
        _riid: *const GUID,
        rgsznames: *const windows::core::PCWSTR,
        cnames: u32,
        _lcid: u32,
        rgdispid: *mut i32,
    ) -> windows::core::Result<()> {
        if rgsznames.is_null() || rgdispid.is_null() || cnames == 0 {
            return Err(E_NOINTERFACE.into());
        }
        let name = unsafe { (*rgsznames).to_string()? };
        let dispid = self
            .dispid_names
            .iter()
            .find(|(_, v)| v.eq_ignore_ascii_case(&name))
            .map(|(k, _)| *k)
            .ok_or_else(|| windows::core::Error::from(E_NOINTERFACE))?;
        unsafe { *rgdispid = dispid };
        Ok(())
    }

    fn Invoke(
        &self,
        dispidmember: i32,
        _riid: *const GUID,
        _lcid: u32,
        _wflags: DISPATCH_FLAGS,
        pdispparams: *const DISPPARAMS,
        pvarresult: *mut VARIANT,
        _pexcepinfo: *mut EXCEPINFO,
        _puargerr: *mut u32,
    ) -> windows::core::Result<()> {
        let Some(event_name) = self.dispid_names.get(&dispidmember) else {
            return Ok(());
        };

        let mut args = Vec::new();
        if !pdispparams.is_null() {
            let dp = unsafe { &*pdispparams };
            if !dp.rgvarg.is_null() && dp.cArgs > 0 {
                let raw_slice =
                    unsafe { std::slice::from_raw_parts(dp.rgvarg, dp.cArgs as usize) };
                args.reserve(raw_slice.len());
                for raw_var in raw_slice.iter().rev() {
                    if let Ok(val) = OleVariant::try_from(raw_var) {
                        args.push(val);
                    } else {
                        args.push(OleVariant::Empty);
                    }
                }
            }
        }

        if let Ok(mut cb) = self.handler.lock() {
            let ret = (cb)(event_name, &args);
            if !pvarresult.is_null()
                && let Ok(raw_ret) = VARIANT::try_from(&ret)
            {
                unsafe {
                    let _ = VariantClear(pvarresult);
                    *pvarresult = raw_ret;
                }
            }
        }
        Ok(())
    }
}

pub struct OleEventData {
    cookie: u32,
    connection_point: IConnectionPoint,
}

impl OleEventData {
    pub fn new<F>(oledata: &OleData, itf: Option<&str>, handler: F) -> Result<Self>
    where
        F: FnMut(&str, &[OleVariant]) -> OleVariant + Send + 'static,
    {
        ev_advise(oledata, itf, Box::new(handler))
    }

    pub fn message_loop() {
        let mut msg = MSG::default();
        unsafe {
            while PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE).as_bool() {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
    }
}

impl Drop for OleEventData {
    fn drop(&mut self) {
        let _ = unsafe { self.connection_point.Unadvise(self.cookie) };
    }
}

#[derive(Debug)]
struct GuidInfo {
    pub guid: Option<GUID>,
    pub typeinfo: Option<ITypeInfo>,
}

fn find_iid(oledata: &OleData, pitf: Option<&str>, piid: &GUID) -> Result<GuidInfo> {
    let typeinfo = unsafe { oledata.as_raw().GetTypeInfo(0, GetUserDefaultLCID()) }?;

    let mut typelib = None;
    let mut index = 0;
    unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut index) }?;
    let typelib = typelib.unwrap();

    if pitf.is_none() {
        return Ok(GuidInfo {
            guid: Some(*piid),
            typeinfo: Some(unsafe { typelib.GetTypeInfoOfGuid(piid)? }),
        });
    }
    let pitf = pitf.unwrap();
    let count = unsafe { typelib.GetTypeInfoCount() };
    for index in 0..count {
        let Ok(typeinfo) = (unsafe { typelib.GetTypeInfo(index) }) else {
            continue;
        };
        let Ok(type_attr) = TypeAttrGuard::new(typeinfo.clone()) else {
            continue;
        };

        if type_attr.typekind == TKIND_COCLASS {
            for type_ in 0..type_attr.cImplTypes {
                let Ok(ref_type) = (unsafe { typeinfo.GetRefTypeOfImplType(type_ as u32) }) else {
                    continue;
                };
                let Ok(impl_type_info) = (unsafe { typeinfo.GetRefTypeInfo(ref_type) }) else {
                    continue;
                };

                let mut bstr = BSTR::default();
                let result = unsafe {
                    impl_type_info.GetDocumentation(
                        -1,
                        Some(&mut bstr),
                        None,
                        ptr::null_mut(),
                        None,
                    )
                };
                if result.is_ok()
                    && pitf == bstr
                    && let Ok(impl_type_attr) = TypeAttrGuard::new(impl_type_info.clone())
                {
                    let guid = impl_type_attr.guid;
                    return Ok(GuidInfo {
                        guid: Some(guid),
                        typeinfo: Some(impl_type_info),
                    });
                }
            }
        }
    }
    let msg = format!("failed to find GUID or ITypeInfo for {pitf}");
    Err(windows::core::Error::new(E_NOINTERFACE, msg).into())
}



fn ev_advise(
    oledata: &OleData,
    itf: Option<&str>,
    handler: EventCallback,
) -> Result<OleEventData> {
    let guid_info = if itf.is_some() {
        find_iid(oledata, itf, &GUID::zeroed())?
    } else {
        find_default_source(oledata)?
    };
    let connection_point_container: IConnectionPointContainer = oledata.as_raw().cast()?;
    let guid = guid_info.guid.ok_or_else(|| {
        windows::core::Error::new(E_NOINTERFACE, "missing source interface GUID")
    })?;
    let connection_point = unsafe { connection_point_container.FindConnectionPoint(&guid)? };
    let typeinfo = guid_info.typeinfo.ok_or_else(|| {
        windows::core::Error::new(E_NOINTERFACE, "missing source interface ITypeInfo")
    })?;
    let mut dispid_names = HashMap::new();
    if let Ok(attr) = TypeAttrGuard::new(typeinfo.clone()) {
        for i in 0..attr.cFuncs as u32 {
            if let Ok(fd) = FuncDescGuard::new(typeinfo.clone(), i) {
                let memid = fd.memid;
                let mut names = [BSTR::default(); 1];
                let mut count = 0;
                if unsafe { typeinfo.GetNames(memid, &mut names, &mut count) }.is_ok()
                    && count > 0
                    && let Ok(name) = String::try_from(&names[0])
                {
                    dispid_names.insert(memid, name);
                }
            }
        }
    }
    let iev = IEventSinkObject {
        dispid_names,
        handler: Mutex::new(handler),
    };
    let sink: IUnknown = iev.into();
    let cookie = unsafe { connection_point.Advise(&sink)? };
    Ok(OleEventData {
        cookie,
        connection_point,
    })
}

fn find_coclass(typeinfo: &ITypeInfo, typeattr: &TYPEATTR) -> Result<(ITypeInfo, TypeAttrGuard)> {
    let mut typelib = None;
    unsafe { typeinfo.GetContainingTypeLib(&mut typelib, ptr::null_mut()) }?;
    let typelib = typelib.unwrap();
    let count = unsafe { typelib.GetTypeInfoCount() };
    for i in 0..count {
        let Ok(typeinfo2) = (unsafe { typelib.GetTypeInfo(i) }) else {
            continue;
        };
        let Ok(typeattr2) = TypeAttrGuard::new(typeinfo2.clone()) else {
            continue;
        };
        if typeattr2.typekind != TKIND_COCLASS {
            continue;
        }
        for j in 0..typeattr2.cImplTypes {
            let Ok(flags) = (unsafe { typeinfo2.GetImplTypeFlags(j as u32) }) else {
                continue;
            };
            if flags & IMPLTYPEFLAG_FDEFAULT == IMPLTYPEFLAGS(0) {
                continue;
            }
            let Ok(href) = (unsafe { typeinfo2.GetRefTypeOfImplType(j as u32) }) else {
                continue;
            };
            let Ok(reftypeinfo) = (unsafe { typeinfo2.GetRefTypeInfo(href) }) else {
                continue;
            };
            let Ok(reftypeattr) = TypeAttrGuard::new(reftypeinfo) else {
                continue;
            };
            if typeattr.guid == reftypeattr.guid {
                return Ok((typeinfo2, typeattr2));
            }
        }
    }
    let msg = format!("failed to find coclass for {:?}", typeattr.guid);
    Err(windows::core::Error::new(E_NOINTERFACE, msg).into())
}

fn find_default_source_from_typeinfo(
    typeinfo: &ITypeInfo,
    type_attr: &TYPEATTR,
) -> Result<ITypeInfo> {
    /* Enumerate all implemented types of the COCLASS */
    let mut result = Ok(());
    let mut ret_type_info = None;
    for i in 0..type_attr.cImplTypes {
        let flags = unsafe { typeinfo.GetImplTypeFlags(i as u32) };
        let Ok(flags) = flags else {
            continue;
        };

        /*
           looking for the [default] [source]
           we just hope that it is a dispinterface :-)
        */
        if (flags & IMPLTYPEFLAG_FDEFAULT) != IMPLTYPEFLAGS(0)
            && (flags & IMPLTYPEFLAG_FSOURCE) != IMPLTYPEFLAGS(0)
        {
            let hreftype = unsafe { typeinfo.GetRefTypeOfImplType(i as u32) };
            let Ok(hreftype) = hreftype else {
                continue;
            };
            let reftypeinfo = unsafe { typeinfo.GetRefTypeInfo(hreftype) };
            if let Err(error) = reftypeinfo {
                result = Err(error);
            } else {
                let ref_type_info = reftypeinfo.unwrap();
                ret_type_info = Some(ref_type_info);
                break;
            }
        }
    }
    if let Err(error) = result {
        Err(error.into())
    } else {
        ret_type_info.ok_or_else(|| {
            windows::core::Error::new(E_NOINTERFACE, "no default source interface found").into()
        })
    }
}

fn find_default_source(ole: &OleData) -> Result<GuidInfo> {
    if let Ok(provide_class_info2) = ole.as_raw().cast::<IProvideClassInfo2>()
        && let Ok(piid) =
            unsafe { provide_class_info2.GetGUID(GUIDKIND_DEFAULT_SOURCE_DISP_IID.0 as u32) }
        && let Ok(guidinfo) = find_iid(ole, None, &piid)
    {
        return Ok(guidinfo);
    }

    let mut typeinfo = None;
    if let Ok(provide_class_info) = ole.as_raw().cast::<IProvideClassInfo>()
        && let Ok(classinfo) = unsafe { provide_class_info.GetClassInfo() }
    {
        typeinfo = Some(classinfo);
    }
    if typeinfo.is_none() {
        typeinfo = Some(unsafe { ole.as_raw().GetTypeInfo(0, GetUserDefaultLCID()) }?);
    }
    let typeinfo = typeinfo.unwrap();
    let typeattr = TypeAttrGuard::new(typeinfo.clone())?;

    let mut pptypeinfo = find_default_source_from_typeinfo(&typeinfo, &typeattr);
    if pptypeinfo.is_err()
        && let Ok((coclass_info, coclass_attr)) = find_coclass(&typeinfo, &typeattr)
    {
        pptypeinfo = find_default_source_from_typeinfo(&coclass_info, &coclass_attr);
    }

    let pptypeinfo = pptypeinfo?;

    /* Determine IID of default source interface */
    let pptypeattr = TypeAttrGuard::new(pptypeinfo.clone())?;
    let piid = pptypeattr.guid;
    Ok(GuidInfo {
        guid: Some(piid),
        typeinfo: Some(pptypeinfo),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::{Arc, Mutex};

    #[test]
    fn test_win32ole_event_advise_and_missing_interface() {
        let dict = OleData::new("Scripting.Dictionary", None, None).unwrap();
        let res = OleEventData::new(&dict, None, |_, _| OleVariant::Empty);
        assert!(res.is_err());

        let ie = OleData::new("InternetExplorer.Application", None, None);
        if let Ok(ie) = ie {
            let events = Arc::new(Mutex::new(Vec::<String>::new()));
            let events_clone = Arc::clone(&events);
            let ev = OleEventData::new(&ie, Some("DWebBrowserEvents2"), move |name, _args| {
                events_clone.lock().unwrap().push(name.to_string());
                OleVariant::Empty
            });
            assert!(ev.is_ok());
            let _ = ie.call("Quit", &[]);
            OleEventData::message_loop();
            drop(ev);
        }
    }
}


