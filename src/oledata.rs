use std::ptr;

use windows::{
    Win32::{
        Globalization::GetUserDefaultLCID,
        System::{
            Com::*,
            Environment::ExpandEnvironmentStringsW,
            Ole::*,
            Registry::{HKEY_LOCAL_MACHINE, RegConnectRegistryW},
            Variant::VARIANT,
        },
    },
    core::{BSTR, GUID, HRESULT, HSTRING, Interface, PCWSTR, PWSTR},
};
use windows_registry::{Key, Type};

use crate::{
    OleTypeData, OleTypeLibData,
    error::{ComArgumentErrorType, Error, OleError, Result},
    ole_initialized,
    olemethoddata::{OleMethodData, ole_methods_from_typeinfo},
    util::{get_class_id, guards::VariantGuard},
    variant::OleVariant,
};



pub struct OleData {
    dispatch: IDispatch,
}
impl OleData {
    pub fn from_dispatch(dispatch: IDispatch) -> Self {
        Self { dispatch }
    }

    pub fn as_raw(&self) -> &IDispatch {
        &self.dispatch
    }

    /// Returns a new OLE Automation object.
    /// The first argument `svr_name` specifies the OLE Automation server and should be a GUID (CLSID) or PROGID.
    ///
    pub fn new<S: AsRef<str>>(svr_name: S, host: Option<S>, license: Option<S>) -> Result<Self> {
        ole_initialized();
        let svr_name = svr_name.as_ref();
        if let Some(host) = host {
            let host = host.as_ref();
            return ole_create_dcom(svr_name, host /*, others*/);
        }

        /* get CLSID from OLE server name */
        let clsid = get_class_id(svr_name)?;

        let result: windows::core::Result<IDispatch> = match license {
            None => {
                /* get IDispatch interface */
                let flags = CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER;
                unsafe { CoCreateInstance(&clsid, None, flags) }
            }
            Some(license) => {
                let result = unsafe {
                    CoGetClassObject::<IClassFactory2>(
                        &clsid,
                        CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER,
                        None,
                    )
                };
                match result {
                    Ok(class_factory) => {
                        let license = license.as_ref();
                        let bstrkey = BSTR::from(license);
                        unsafe { class_factory.CreateInstanceLic(None, None, &bstrkey) }
                    }
                    Err(error) => Err(error),
                }
            }
        };

        if let Err(error) = result {
            return Err(OleError::runtime(
                error,
                format!("failed to create WIN32OLE object from `{svr_name}`"),
            )
            .into());
        }
        let dispatch = result.unwrap();

        Ok(OleData { dispatch })
    }

    /* TODO: will have to figure out if the extra arguments are really necessary for the Rust
       implementation. The signature for the Ruby function is `fole_s_connect(int argc, VALUE *argv, VALUE self)`
       and then inside the function there is `rb_scan_args(argc, argv, "1*", &svr_name, &others);`
       The `svr_name` is a mandatory argument and it's extracted from `argv`. There is a splatted argument that goes
       into `others`. `self` in the function signature is passed to `create_win32ole_object(self, pDispatch, argc, argv)`
       which allows the creation of the oledata object. I don't see any use of `argc` and `argv` in this particular
       call to `create_win32ole_object`.
    */
    pub fn connect<S: AsRef<str>>(svr_name: S /*, VALUE *argv, VALUE self*/) -> Result<Self> {
        ole_initialized();
        let svr_name = svr_name.as_ref();

        /* get CLSID from OLE server name */
        let clsid = get_class_id(svr_name);
        if clsid.is_err() {
            return ole_bind_obj(svr_name);
        }

        let clsid = clsid.unwrap();

        let mut unknown = None;
        let result = unsafe { GetActiveObject(&clsid, None, &mut unknown) };
        if let Err(error) = result {
            return Err(
                OleError::runtime(error, format!("OLE server `{svr_name}` not running")).into(),
            );
        }
        let unknown = unknown.unwrap();
        let dispatch: windows::core::Result<IDispatch> = unknown.cast();
        if let Err(error) = dispatch {
            return Err(OleError::runtime(
                error,
                format!("failed to create WIN32OLE server `{svr_name}`"),
            )
            .into());
        }
        let dispatch = dispatch.unwrap();

        Ok(OleData { dispatch })
    }
    pub fn get_ids_of_names<S: AsRef<str>>(&self, names: &[S]) -> Result<Vec<i32>> {
        let namelen = names.len();
        let hstrings: Vec<HSTRING> = names.iter().map(|n| HSTRING::from(n.as_ref())).collect();
        let wnames: Vec<PCWSTR> = hstrings.iter().map(|h| PCWSTR::from_raw(h.as_ptr())).collect();
        let mut dispids = vec![0; namelen];

        let result = unsafe {
            self.dispatch.GetIDsOfNames(
                &GUID::zeroed(),
                wnames.as_ptr(),
                wnames.len() as u32,
                GetUserDefaultLCID(),
                dispids.as_mut_ptr(),
            )
        };
        match result {
            Err(error) => Err(Error::Windows(error)),
            Ok(()) => Ok(dispids),
        }
    }
    pub fn responds_to<S: AsRef<str>>(&self, method: S) -> bool {
        let method_hstring = HSTRING::from(method.as_ref());
        let methods = [PCWSTR::from_raw(method_hstring.as_ptr())];
        let mut dispid = 0;

        unsafe {
            self.dispatch
                .GetIDsOfNames(
                    &GUID::zeroed(),
                    methods.as_ptr(),
                    1,
                    GetUserDefaultLCID(),
                    &mut dispid,
                )
                .is_ok()
        }
    }
    fn get_type_info(&self) -> Result<ITypeInfo> {
        let typeinfo = unsafe { self.dispatch.GetTypeInfo(0, GetUserDefaultLCID()) };
        match typeinfo {
            Ok(typeinfo) => Ok(typeinfo),
            Err(error) => Err(OleError::interface(error, "failed to GetTypeInfo").into()),
        }
    }
    pub fn ole_type(&self) -> Result<OleTypeData> {
        let typeinfo = self.get_type_info()?;
        OleTypeData::try_from(typeinfo)
    }
    pub fn ole_typelib(&self) -> Result<OleTypeLibData> {
        let typeinfo = self.get_type_info()?;
        OleTypeLibData::try_from(&typeinfo)
    }
    fn raw_ole_methods(&self, mask: INVOKEKIND) -> Result<Vec<OleMethodData>> {
        let mut methods = vec![];

        let typeinfo = self.typeinfo_from_ole()?;
        methods.extend(ole_methods_from_typeinfo(typeinfo, mask)?);
        Ok(methods)
    }
    pub fn ole_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKEKIND(
            INVOKE_FUNC.0
                | INVOKE_PROPERTYGET.0
                | INVOKE_PROPERTYPUT.0
                | INVOKE_PROPERTYPUTREF.0,
        ))
    }
    pub fn ole_get_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKE_PROPERTYGET)
    }
    pub fn ole_put_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKEKIND(INVOKE_PROPERTYPUT.0 | INVOKE_PROPERTYPUTREF.0))
    }
    pub fn ole_func_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKE_FUNC)
    }
    fn typeinfo_from_ole(&self) -> Result<ITypeInfo> {
        let typeinfo = self.get_type_info()?;

        let mut bstrname = BSTR::default();
        unsafe {
            typeinfo.GetDocumentation(-1, Some(&mut bstrname), None, ptr::null_mut(), None)?
        };
        let type_ = bstrname;
        let mut typelib: Option<ITypeLib> = None;
        let mut i = 0;
        let result = unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut i) };
        if let Err(error) = result {
            return Err(OleError::interface(error, "failed to GetContainingTypeLib").into());
        };

        let typelib = typelib.unwrap();

        let count = unsafe { typelib.GetTypeInfoCount() };
        let mut ret_type_info = None;
        for idx in 0..count {
            let mut class_name = BSTR::default();
            let doc_res = unsafe {
                typelib.GetDocumentation(idx as i32, Some(&mut class_name), None, ptr::null_mut(), None)
            };
            if doc_res.is_ok()
                && class_name == type_
                && let Ok(ret_type) = unsafe { typelib.GetTypeInfo(idx) }
            {
                ret_type_info = Some(ret_type);
                break;
            }
        }
        ret_type_info.ok_or_else(|| {
            OleError::interface(
                windows::core::Error::from_hresult(windows::Win32::Foundation::TYPE_E_ELEMENTNOTFOUND),
                "matching ITypeInfo not found in containing ITypeLib",
            )
            .into()
        })
    }
    pub fn ole_query_interface<H: Into<HSTRING>>(&self, str_iid: H) -> Result<OleData> {
        let str_iid = str_iid.into();
        let iid = match unsafe { CLSIDFromString(&str_iid) } {
            Ok(guid) => guid,
            Err(error) => {
                return Err(OleError::runtime(
                    error,
                    format!("invalid iid: `{}`", str_iid.display()),
                )
                .into());
            }
        };
        let mut dispatch_interface = ptr::null_mut();
        let result = unsafe { self.dispatch.query(&iid, &mut dispatch_interface) };
        let result = result.ok();
        if let Err(error) = result {
            Err(error.into())
        } else {
            let dispatch: IDispatch =
                unsafe { <IDispatch as Interface>::from_raw(dispatch_interface as *mut _) };
            Ok(OleData { dispatch })
        }
    }
    pub fn ole_method_help<S: AsRef<str>>(&self, cmdname: S) -> Result<OleMethodData> {
        let cmdname = cmdname.as_ref();
        let typeinfo = self.typeinfo_from_ole();
        let Ok(typeinfo) = typeinfo else {
            return Err(Error::Custom(format!(
                "failed to get ITypeInfo: {}",
                typeinfo.err().unwrap()
            )));
        };
        let obj = OleMethodData::from_typeinfo(typeinfo, cmdname)?;

        if let Some(obj) = obj {
            Ok(obj)
        } else {
            Err(Error::Custom(format!("not found {cmdname}",)))
        }
    }

    pub fn invoke<S: AsRef<str>>(
        &self,
        name: S,
        dp: &mut DISPPARAMS,
        flags: DISPATCH_FLAGS,
    ) -> Result<OleVariant> {
        let ids = self.get_ids_of_names(&[name.as_ref()])?;

        let mut excep = EXCEPINFO::default();
        let mut arg_err = 0;
        let mut raw_result = VariantGuard::new(VARIANT::default());

        let res = unsafe {
            self.dispatch.Invoke(
                ids[0],
                &GUID::zeroed(),
                GetUserDefaultLCID(),
                flags,
                dp,
                Some(raw_result.as_mut_ptr()),
                Some(&mut excep),
                Some(&mut arg_err),
            )
        };

        match res {
            Ok(()) => OleVariant::try_from(&*raw_result),
            Err(e) => Err(match e.code() {
                /* DISP_E_EXCEPTION */ HRESULT(-2147352567) => Error::Exception(excep),
                /* DISP_E_TYPEMISMATCH */
                HRESULT(-2147352571) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::TypeMismatch,
                    arg_err,
                },
                /* DISP_E_PARAMNOTFOUND */
                HRESULT(-2147352572) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::ParameterNotFound,
                    arg_err,
                },
                _ => e.into(),
            }),
        }
    }

    /// Get a property from a COM object
    pub fn get(&self, name: &str, args: &[OleVariant]) -> Result<OleVariant> {
        let mut guards = args
            .iter()
            .rev()
            .map(|a| VARIANT::try_from(a).map(VariantGuard::new))
            .collect::<Result<Vec<_>>>()?;
        let mut dp = DISPPARAMS {
            cArgs: guards.len() as u32,
            rgvarg: if guards.is_empty() {
                ptr::null_mut()
            } else {
                guards.as_mut_ptr() as *mut VARIANT
            },
            ..Default::default()
        };
        self.invoke(name, &mut dp, DISPATCH_PROPERTYGET)
    }

    /// Set a property on a COM object (automatically uses `DISPATCH_PROPERTYPUTREF` for COM objects).
    pub fn put(&self, name: &str, value: &OleVariant) -> Result<()> {
        let flags = match value {
            OleVariant::Dispatch(_) | OleVariant::Unknown(_) => DISPATCH_PROPERTYPUTREF,
            _ => DISPATCH_PROPERTYPUT,
        };
        let mut raw_val = VariantGuard::new(VARIANT::try_from(value)?);
        let mut id = DISPID_PROPERTYPUT;
        let mut dp = DISPPARAMS {
            cArgs: 1,
            rgvarg: raw_val.as_mut_ptr(),
            cNamedArgs: 1,
            rgdispidNamedArgs: &mut id,
        };
        self.invoke(name, &mut dp, flags).map(|_| ())
    }

    /// Call a method on a COM object
    pub fn call(&self, name: &str, args: &[OleVariant]) -> Result<OleVariant> {
        let mut guards = args
            .iter()
            .rev()
            .map(|a| VARIANT::try_from(a).map(VariantGuard::new))
            .collect::<Result<Vec<_>>>()?;
        let mut dp = DISPPARAMS {
            cArgs: guards.len() as u32,
            rgvarg: if guards.is_empty() {
                ptr::null_mut()
            } else {
                guards.as_mut_ptr() as *mut VARIANT
            },
            ..Default::default()
        };
        self.invoke(name, &mut dp, DISPATCH_METHOD)
    }

    /// Call a method with positional arguments followed by named `(param_name, value)` pairs.
    pub fn call_named(
        &self,
        name: &str,
        positional_args: &[OleVariant],
        named_args: &[(&str, OleVariant)],
    ) -> Result<OleVariant> {
        let mut lookup_names = Vec::with_capacity(1 + named_args.len());
        lookup_names.push(name);
        lookup_names.extend(named_args.iter().map(|(k, _)| *k));
        let ids = self.get_ids_of_names(&lookup_names)?;
        let member_dispid = ids[0];
        let mut named_dispids: Vec<i32> = ids[1..].iter().rev().copied().collect();

        let mut all_guards = Vec::with_capacity(positional_args.len() + named_args.len());
        for (_, val) in named_args.iter().rev() {
            all_guards.push(VariantGuard::new(VARIANT::try_from(val)?));
        }
        for val in positional_args.iter().rev() {
            all_guards.push(VariantGuard::new(VARIANT::try_from(val)?));
        }

        let dp = DISPPARAMS {
            cArgs: all_guards.len() as u32,
            rgvarg: if all_guards.is_empty() {
                ptr::null_mut()
            } else {
                all_guards.as_mut_ptr() as *mut VARIANT
            },
            cNamedArgs: named_dispids.len() as u32,
            rgdispidNamedArgs: if named_dispids.is_empty() {
                ptr::null_mut()
            } else {
                named_dispids.as_mut_ptr()
            },
        };

        let mut excep = EXCEPINFO::default();
        let mut arg_err = 0;
        let mut raw_result = VariantGuard::new(VARIANT::default());
        let res = unsafe {
            self.dispatch.Invoke(
                member_dispid,
                &GUID::zeroed(),
                GetUserDefaultLCID(),
                DISPATCH_METHOD,
                &dp,
                Some(raw_result.as_mut_ptr()),
                Some(&mut excep),
                Some(&mut arg_err),
            )
        };
        drop(all_guards);

        match res {
            Ok(()) => OleVariant::try_from(&*raw_result),
            Err(e) => Err(match e.code() {
                HRESULT(-2147352567) => Error::Exception(excep),
                HRESULT(-2147352571) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::TypeMismatch,
                    arg_err,
                },
                HRESULT(-2147352572) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::ParameterNotFound,
                    arg_err,
                },
                _ => e.into(),
            }),
        }
    }

    /// Iterate over a COM collection exposing `DISPID_NEWENUM` (`-4`) / `IEnumVARIANT`.
    pub fn iter(&self) -> Result<OleEnumIter> {
        let dp = DISPPARAMS::default();
        let mut raw_result = VariantGuard::new(VARIANT::default());
        unsafe {
            self.dispatch.Invoke(
                DISPID_NEWENUM,
                &GUID::zeroed(),
                GetUserDefaultLCID(),
                DISPATCH_PROPERTYGET | DISPATCH_METHOD,
                &dp,
                Some(raw_result.as_mut_ptr()),
                None,
                None,
            )?;
        }
        let val = OleVariant::try_from(&*raw_result)?;
        let enum_variant: IEnumVARIANT = match val {
            OleVariant::Unknown(unk) => unk.cast()?,
            OleVariant::Dispatch(disp) => disp.cast()?,
            _ => {
                return Err(Error::Custom(
                    "DISPID_NEWENUM did not return an IUnknown/IDispatch enumerator".into(),
                ));
            }
        };
        Ok(OleEnumIter { enum_variant })
    }
}

pub struct OleEnumIter {
    enum_variant: IEnumVARIANT,
}

impl Iterator for OleEnumIter {
    type Item = Result<OleVariant>;

    fn next(&mut self) -> Option<Self::Item> {
        let mut item = VariantGuard::new(VARIANT::default());
        let mut fetched = 0u32;
        let slice = std::slice::from_mut(&mut item.0);
        let hr = unsafe { self.enum_variant.Next(slice, &mut fetched) };
        if hr.is_err() {
            return Some(Err(windows::core::Error::from(hr).into()));
        }
        if fetched == 0 {
            return None;
        }
        Some(OleVariant::try_from(&*item))
    }
}

pub unsafe fn reg_get_val<P: windows::core::Param<PCWSTR>>(key: &Key, subkey: P) -> Result<String> {
    let subkey_param = unsafe { subkey.param() };
    let subkey_pcwstr = subkey_param.abi();
    let (ty, _) = unsafe { key.raw_get_info(subkey_pcwstr)? };
    let subkey_str = if subkey_pcwstr.is_null() {
        String::new()
    } else {
        unsafe { subkey_pcwstr.to_string()? }
    };
    let data = HSTRING::from(key.get_string(&subkey_str)?);
    if ty == Type::ExpandString {
        let ret = unsafe { ExpandEnvironmentStringsW(&data, None) };
        if ret == 0 {
            return Err(windows::core::Error::from_thread().into());
        }
        let mut buf = vec![0u16; ret as usize];
        let written = unsafe { ExpandEnvironmentStringsW(&data, Some(&mut buf)) };
        if written == 0 {
            return Err(windows::core::Error::from_thread().into());
        }
        let len = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
        return Ok(String::from_utf16_lossy(&buf[..len]));
    }
    Ok(String::try_from(data)?)
}

fn ole_bind_obj<H: Into<HSTRING>>(
    moniker: H, /*int argc, VALUE *argv, VALUE self*/
) -> Result<OleData> {
    ole_initialized();
    let buf = moniker.into();

    let mut eaten = 0;

    let bind_ctx = unsafe { CreateBindCtx(0) };
    if let Err(error) = bind_ctx {
        return Err(OleError::runtime(error, "failed to create bind context").into());
    }
    let bind_ctx = bind_ctx.unwrap();
    let mut moniker = None;

    let result = unsafe { MkParseDisplayName(&bind_ctx, &buf, &mut eaten, &mut moniker) };
    if let Err(error) = result {
        return Err(OleError::runtime(
            error,
            format!("failed to parse display name of moniker `{}`", buf.display()),
        )
        .into());
    }
    let moniker = moniker.unwrap();

    let result: windows::core::Result<IDispatch> = unsafe { moniker.BindToObject(&bind_ctx, None) };
    if let Err(error) = result {
        return Err(OleError::runtime(
            error,
            format!("failed to bind moniker `{}`", buf.display()),
        )
        .into());
    }
    let dispatch = result.unwrap();
    Ok(OleData { dispatch })
}

fn clsid_from_remote<H: Into<HSTRING>, S: AsRef<str>>(host: H, com: S) -> Result<GUID> {
    let host = host.into();
    let mut hlm = windows::Win32::System::Registry::HKEY::default();
    let result = unsafe { RegConnectRegistryW(&host, HKEY_LOCAL_MACHINE, &mut hlm) };
    if result.is_err() {
        return Err(windows::core::Error::from(result).into());
    };
    let mut subkey = String::from("SOFTWARE\\Classes\\");
    subkey.push_str(com.as_ref());
    subkey.push_str("\\CLSID");
    let hlm = unsafe { Key::from_raw(hlm.0) };
    let result = hlm.open(subkey);
    if let Err(error) = result {
        Err(error.into())
    } else {
        let hpid = result.unwrap();
        let result = hpid.get_string("");
        if let Ok(value) = result {
            let type_ = hpid.get_type("");
            if let Ok(type_) = type_ {
                if type_ == Type::String {
                    let value_hstring = HSTRING::from(value);
                    match unsafe { CLSIDFromString(&value_hstring) } {
                        Ok(guid) => Ok(guid),
                        Err(error) => Err(OleError::runtime(
                            error,
                            format!("unknown OLE server: `{}`", value_hstring.display()),
                        )
                        .into()),
                    }
                } else {
                    Err(Error::Custom("unexpected registry value type for remote CLSID".into()))
                }
            } else {
                Err(type_.unwrap_err().into())
            }
        } else {
            Err(result.unwrap_err().into())
        }
    }
}

fn ole_create_dcom<S: AsRef<str>>(ole: S, host: S) -> Result<OleData> {
    let host = host.as_ref();
    let ole = ole.as_ref();

    let clsctx = CLSCTX_REMOTE_SERVER;
    let ole_hstring = HSTRING::from(ole);
    let clsid = match unsafe { CLSIDFromProgID(&ole_hstring) } {
        Ok(clsid) => Ok(clsid),
        Err(_) => match clsid_from_remote(host, ole) {
            Ok(clsid) => Ok(clsid),
            Err(_) => unsafe { CLSIDFromString(&ole_hstring) },
        },
    };

    if let Err(error) = clsid {
        return Err(OleError::runtime(error, format!("unknown OLE server: `{ole}`")).into());
    }

    let clsid = clsid.unwrap();
    let host_hstring = HSTRING::from(host);
    let serverinfo = COSERVERINFO {
        pwszName: PWSTR::from_raw(host_hstring.as_ptr() as *mut u16),
        ..Default::default()
    };
    let multi_qi = MULTI_QI {
        pIID: &IDispatch::IID,
        ..Default::default()
    };
    let mut multi_qi_arr = vec![multi_qi; 1];
    let result =
        unsafe { CoCreateInstanceEx(&clsid, None, clsctx, Some(&serverinfo), &mut multi_qi_arr) };
    if let Err(error) = result {
        return Err(OleError::runtime(
            error,
            format!("failed to create DCOM server `{ole}` in `{host}`"),
        )
        .into());
    }

    let multi_qi = multi_qi_arr.pop().unwrap();
    Ok(OleData {
        dispatch: multi_qi.pItf.as_ref().unwrap().cast::<IDispatch>().unwrap(),
    })
}



#[cfg(test)]
mod tests {
    #[test]
    fn test_methods() {
        let obj = super::OleData::new("Scripting.Dictionary", None, None);
        assert!(obj.is_ok());
        let obj = obj.unwrap();

        let methods = obj.ole_methods();
        assert!(methods.is_ok());
        let methods = methods.unwrap();

        let res: Vec<&super::OleMethodData> = methods
            .iter()
            .filter(|m| m.invoke_kind() == crate::InvokeKind::PropertyPutRef)
            .collect();
        assert_eq!(res.len(), 1);
        assert_eq!(res[0].name(), "Item");

        assert!(obj.responds_to("Add"));
        assert!(!obj.responds_to("DefinitelyDoesNotExist"));
        let add_ids = obj.get_ids_of_names(&["Add", "Key", "Item"]).unwrap();
        assert_eq!(add_ids.len(), 3);
        let count_ids = obj.get_ids_of_names(&["Count"]).unwrap();
        assert_eq!(count_ids.len(), 1);
        assert!(obj.get_ids_of_names(&["DefinitelyDoesNotExist"]).is_err());
        assert!(obj.ole_method_help("DefinitelyDoesNotExist").is_err());
    }

    #[test]
    fn test_invoke_get_put_call_dictionary() {
        use crate::variant::OleVariant;

        let dict = super::OleData::new("Scripting.Dictionary", None, None).unwrap();
        dict.put("CompareMode", &OleVariant::I4(1)).unwrap();
        assert_eq!(dict.get("CompareMode", &[]).unwrap(), OleVariant::I4(1));

        dict.call(
            "Add",
            &[OleVariant::Bstr("key1".into()), OleVariant::I4(42)],
        )
        .unwrap();
        assert_eq!(dict.get("Count", &[]).unwrap(), OleVariant::I4(1));
        assert_eq!(
            dict.call("Exists", &[OleVariant::Bstr("key1".into())])
                .unwrap(),
            OleVariant::Bool(true)
        );
        assert_eq!(
            dict.get("Item", &[OleVariant::Bstr("key1".into())])
                .unwrap(),
            OleVariant::I4(42)
        );

        dict.call("RemoveAll", &[]).unwrap();
        assert_eq!(dict.get("Count", &[]).unwrap(), OleVariant::I4(0));
    }

    #[test]
    fn test_ole_args_macro_named_args_and_enum_iter() {
        use crate::{ole_args, variant::OleVariant};

        let dict = super::OleData::new("Scripting.Dictionary", None, None).unwrap();
        dict.call("Add", ole_args!["alpha", 100i32]).unwrap();
        dict.call_named(
            "Add",
            &[],
            &[
                ("Key", OleVariant::from("beta")),
                ("Item", OleVariant::from(200i32)),
            ],
        )
        .unwrap();

        let keys: Vec<String> = dict
            .iter()
            .unwrap()
            .map(|item| String::try_from(item.unwrap()).unwrap())
            .collect();
        assert_eq!(keys, vec!["alpha".to_string(), "beta".to_string()]);
    }
}
