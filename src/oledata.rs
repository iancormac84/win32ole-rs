use std::{ffi::OsStr, os::windows::ffi::OsStrExt, ptr};

use windows::{
    Win32::{
        CoCreateInstance,
        combaseapi::{CLSIDFromProgID, CLSIDFromString, CoCreateInstanceEx, CoGetClassObject},
        oaidl::{
            DISPID, DISPID_PROPERTYPUT, DISPPARAMS, EXCEPINFO, IDispatch, INVOKE_FUNC,
            INVOKE_PROPERTYGET, INVOKE_PROPERTYPUT, INVOKE_PROPERTYPUTREF, ITypeInfo, ITypeLib,
            VARIANT,
        },
        objbase::{CreateBindCtx, MkParseDisplayName},
        objidlbase::{COSERVERINFO, MULTI_QI},
        ocidl::IClassFactory2,
        oleauto::{DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, GetActiveObject},
        processenv::ExpandEnvironmentStringsW,
        winnls::GetUserDefaultLCID,
        winreg::{HKEY_LOCAL_MACHINE, RegConnectRegistryW},
        wtypesbase::{CLSCTX_INPROC_SERVER, CLSCTX_LOCAL_SERVER, CLSCTX_REMOTE_SERVER},
    },
    core::{BSTR, GUID, HRESULT, HSTRING, Interface, PCWSTR, PWSTR},
};
use windows_registry::{Key, Type};

use crate::{
    OleTypeData, OleTypeLibData,
    error::{ComArgumentErrorType, Error, OleError, Result},
    ole_initialized,
    olemethoddata::{OleMethodData, ole_methods_from_typeinfo},
    types::OleClassNames,
    util::get_class_id,
};

/*#[inline]
pub unsafe fn ShowHTMLDialogEx<P0, P1>(
    hwndparent: P0,
    moniker: *const IMoniker,
    dialogflags: u32,
    variant_arg_in: *const VARIANT,
    options: P1,

) -> ::windows::Win32::Foundation::HWND
where
    P0: ::std::convert::Into<::windows::Win32::Foundation::HWND>,
    P1: ::std::convert::Into<::windows::core::InParam<::windows::core::PCWSTR>>,
{
    ::windows::core::link ! ( "Mshtml.dll""system" fn ShowHTMLDialogEx ( hwndparent : ::windows::Win32::Foundation:: HWND , moniker : *const :: windows::Win32::System::Com::IMoniker , dialogflags : u32 , variant_arg_in : Option<*const :: windows::Win32::System::Com::VARIANT> , options:  ) -> ::windows::Win32::Foundation:: HWND );
    ShowHTMLDialogEx(hwndparent.into(), moniker, dialogflags, variant_arg_in)
}*/

pub struct OleData {
    pub dispatch: IDispatch,
}
impl OleData {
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
                let class_factory: *mut IClassFactory2 = ptr::null_mut();
                let res = unsafe {
                    CoGetClassObject(&clsid, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER, None, &IClassFactory2::IID, class_factory as *mut _).ok()
                };
                if res.is_ok() {
                    let license = license.as_ref();
                    let bstrkey = BSTR::from(license);
                    unsafe { (&*class_factory).CreateInstanceLic(None, None, &bstrkey) }
                } else {
                    Err(res.unwrap_err())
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
        let result = unsafe { GetActiveObject(&clsid, ptr::null_mut(), &mut unknown).ok() };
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
    /*pub fn get_ids_of_names<S: Into<String>>(&self, names: &[S]) -> Result<Vec<DISPID>> {
        let namelen = names.len();
        let mut wnames = vec![ptr::null_mut(); namelen];
        for i in 0..namelen {
            let a = &names[i].into();
            wnames[i] = a.encode_utf16().chain(Some(0)).collect::<Vec<u16>>().as_mut_ptr();
        }
        let mut dispids = vec![0; namelen];

        Ok(unsafe {
            self.dispatch.GetIDsOfNames(
                &GUID::zeroed(),
                wnames.as_ptr(),
                wnames.len() as u32,
                GetUserDefaultLCID(),
            )
        }?)
    }*/
    pub fn responds_to<S: Into<String>>(&self, method: S) -> bool {
        let method = method.into();
        let method_pwstr = PWSTR::from_raw(
            method.encode_utf16().chain(Some(0)).collect::<Vec<u16>>().as_mut_ptr(),
        );
        let methods = [method_pwstr.as_ptr()];

        unsafe {
            self.dispatch
                .GetIDsOfNames(&GUID::zeroed(), methods.as_ptr(), 1, GetUserDefaultLCID())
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
    fn raw_ole_methods(&self, mask: i32) -> Result<Vec<OleMethodData>> {
        let mut methods = vec![];

        let typeinfo = self.typeinfo_from_ole()?;
        methods.extend(ole_methods_from_typeinfo(typeinfo, mask)?);
        Ok(methods)
    }
    pub fn ole_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(
            INVOKE_FUNC | INVOKE_PROPERTYGET | INVOKE_PROPERTYPUT | INVOKE_PROPERTYPUTREF,
        )
    }
    pub fn ole_get_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKE_PROPERTYGET)
    }
    pub fn ole_put_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKE_PROPERTYPUT | INVOKE_PROPERTYPUTREF)
    }
    pub fn ole_func_methods(&self) -> Result<Vec<OleMethodData>> {
        self.raw_ole_methods(INVOKE_FUNC)
    }
    fn typeinfo_from_ole(&self) -> Result<ITypeInfo> {
        let typeinfo = self.get_type_info()?;

        let mut bstrname = BSTR::default();
        unsafe {
            typeinfo
                .GetDocumentation(
                    -1,
                    &mut bstrname,
                    ptr::null_mut(),
                    ptr::null_mut(),
                    ptr::null_mut(),
                )
                .ok()?
        };
        let type_ = bstrname;
        let mut typelib: Option<ITypeLib> = None;
        let mut i = 0;
        let result = unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut i).ok() };
        if let Err(error) = result {
            return Err(OleError::interface(error, "failed to GetContainingTypeLib").into());
        };

        let typelib = typelib.unwrap();

        let ole_class_names = OleClassNames::from(&typelib);
        let mut ret_type_info = None;
        for (idx, class_name) in ole_class_names.enumerate() {
            if let Ok(class_name) = class_name {
                if class_name == type_ {
                    let result = unsafe { typelib.GetTypeInfo(idx as u32) };
                    if let Ok(ret_type) = result {
                        ret_type_info = Some(ret_type);
                        break;
                    }
                }
            }
        }
        Ok(ret_type_info.unwrap())
    }
    pub fn ole_query_interface<H: Into<HSTRING>>(&self, str_iid: H) -> Result<OleData> {
        let str_iid = str_iid.into();
        let iid = match unsafe { CLSIDFromString(str_iid.as_ptr()) } {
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

    /*pub fn invoke<S: Into<String>>(
        &self,
        name: S,
        dp: &mut DISPPARAMS,
        flags: u16,
    ) -> Result<VARIANT> {
        let ids = self.get_ids_of_names(&[name])?;

        let mut excep = EXCEPINFO::default();
        let mut arg_err = 0;
        let mut result = VARIANT::default();

        let res = unsafe {
            self.dispatch
                .Invoke(
                    ids[0],
                    &GUID::zeroed(),
                    0x0800, /*LOCALE_SYSTEM_DEFAULT*/
                    flags,
                    dp,
                    Some(&mut result),
                    Some(&mut excep),
                    Some(&mut arg_err),
                )
                .ok()
        };

        match res {
            Ok(()) => Ok(result),
            Err(e) => Err(match e.code() {
                /* DISP_E_EXCEPTION */ HRESULT(0x80020009) => Error::Exception(excep),
                /* DISP_E_TYPEMISMATCH */
                HRESULT(0x80020005) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::TypeMismatch,
                    arg_err,
                },
                /* DISP_E_PARAMNOTFOUND */
                HRESULT(0x80020004) => Error::IDispatchArgument {
                    error_type: ComArgumentErrorType::ParameterNotFound,
                    arg_err,
                },
                _ => e.into(),
            }),
        }
    }

    /// Get a property from a COM object
    ///
    pub fn get(&self, name: &str) -> Result<VARIANT> {
        let mut dp = DISPPARAMS::default();
        self.invoke(name, &mut dp, DISPATCH_PROPERTYGET as u16)
    }

    /// Set a property on a COM object
    ///
    pub fn put(&self, name: &str, value: &mut VARIANT) -> Result<()> {
        let mut dp = DISPPARAMS {
            cArgs: 1,
            rgvarg: value,
            cNamedArgs: 1,
            ..Default::default()
        };
        let mut id = DISPID_PROPERTYPUT;
        dp.rgdispidNamedArgs = &mut id as *mut _;
        self.invoke(name, &mut dp, DISPATCH_PROPERTYPUT as u16)?;
        Ok(())
    }

    /// Call a method on a COM object
    ///
    pub fn call(&self, name: &str, args: Vec<VARIANT>) -> Result<VARIANT> {
        let mut dp = DISPPARAMS::default();
        let args: Vec<VARIANT> = args.into_iter().rev().collect();
        dp.cArgs = args.len() as u32;
        dp.rgvarg = args.as_ptr() as *mut _;
        self.invoke(name, &mut dp, DISPATCH_METHOD as u16)
    }*/
}

pub unsafe fn reg_get_val<N: AsRef<PCWSTR>>(key: &Key, subkey: N) -> Result<String> {
    let (ty, _) = unsafe { key.raw_get_info(&subkey)? };
    let subkey = if subkey.as_ref().is_null() {
        "".to_string()
    } else {
        unsafe { subkey.as_ref().to_string().unwrap() }
    };
    let data = HSTRING::from(key.get_string(&subkey)?);
    if ty == Type::ExpandString {
        let ret = unsafe { ExpandEnvironmentStringsW(&data, None, 0) };
        // Documentation says that if the function fails, the return value is zero. If the buffer is too small,
        // the return value is the required size, in characters, including the null-terminating character.
        // If the function fails, the return value is zero. To get extended error information, call GetLastError.
        if ret == 0 {
            let error = windows::core::Error::from_thread();
            return Err(error.into());
        } else {
            let expanded_data = PWSTR::from_raw(vec![0; ret as usize].as_mut_ptr());
            unsafe { ExpandEnvironmentStringsW(&data, Some(expanded_data), ret) };
            let expanded_data_string = String::from_utf16_lossy(unsafe { expanded_data.as_wide() });
            return Ok(expanded_data_string);
        }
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

    let result = unsafe { MkParseDisplayName(&bind_ctx, buf.as_ptr(), &mut eaten, &mut moniker).ok() };
    if let Err(error) = result {
        return Err(
            OleError::runtime(error, "failed to parse display name of moniker `{buf}`").into(),
        );
    }
    let moniker = moniker.unwrap();

    let result: windows::core::Result<IDispatch> = unsafe { moniker.BindToObject(&bind_ctx, None) };
    if let Err(error) = result {
        return Err(OleError::runtime(error, "failed to bind moniker `buf`").into());
    }
    let dispatch = result.unwrap();
    Ok(OleData { dispatch })
}

fn clsid_from_remote<H: Into<HSTRING>, S: AsRef<str>>(host: H, com: S) -> Result<GUID> {
    let host = host.into();
    let hlm = ptr::null_mut();
    let result = unsafe { RegConnectRegistryW(&host, HKEY_LOCAL_MACHINE, hlm) };
    if result != 0 {
        let hresult = ((result as u32 & 0x0000_FFFF) | 0x8007_0000) as i32;
        return Err(windows::core::Error::from_hresult(HRESULT(hresult)).into());
    };
    let mut subkey = String::from("SOFTWARE\\Classes\\");
    subkey.push_str(com.as_ref());
    subkey.push_str("\\CLSID");
    let hlm = unsafe { Key::from_raw(*hlm as _) };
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
                    match unsafe { CLSIDFromString(value_hstring.as_ptr()) } {
                        Ok(guid) => Ok(guid),
                        Err(error) => Err(OleError::runtime(
                            error,
                            format!("unknown OLE server: `{}`", value_hstring.display()),
                        )
                        .into()),
                    }
                } else {
                    unreachable!()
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
    let clsid = match unsafe { CLSIDFromProgID(ole_hstring.as_ptr()) } {
        Ok(clsid) => Ok(clsid),
        Err(_) => match clsid_from_remote(host, ole) {
            Ok(clsid) => Ok(clsid),
            Err(_) => unsafe { CLSIDFromString(ole_hstring.as_ptr()) },
        },
    };

    if let Err(error) = clsid {
        return Err(OleError::runtime(error, format!("unknown OLE server: `{ole}`")).into());
    }

    let clsid = clsid.unwrap();
    let mut host_vec = OsStr::new(host)
        .encode_wide()
        .chain(Some(0))
        .collect::<Vec<_>>();
    let serverinfo = COSERVERINFO {
        pwszName: PWSTR::from_raw(host_vec.as_mut_ptr()),
        ..Default::default()
    };
    let multi_qi = MULTI_QI {
        pIID: &IDispatch::IID,
        ..Default::default()
    };
    let mut multi_qi_arr = vec![multi_qi; 1];
    let result = unsafe {
        CoCreateInstanceEx(&clsid, None, clsctx, Some(&serverinfo), &mut multi_qi_arr).ok()
    };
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

/*pub enum HelpTarget<'a> {
    OleType(OleTypeData),
    OleMethod(OleMethodData<'a>),
    HelpFile(PathBuf),
}

impl<'a> From<OleTypeData> for HelpTarget<'a> {
    fn from(value: OleTypeData) -> Self {
        HelpTarget::OleType(value)
    }
}

impl<'a> From<OleMethodData<'a>> for HelpTarget<'a> {
    fn from(value: OleMethodData) -> Self {
        HelpTarget::OleMethod(value)
    }
}

impl<'a> From<PathBuf> for HelpTarget<'a> {
    fn from(value: PathBuf) -> Self {
        HelpTarget::HelpFile(value)
    }
}

pub fn ole_show_help<H: Into<HelpTarget>>(target: H, helpcontext: Option<u32>) -> Result<HWND> {
    let target = target.into();
    use HelpTarget::*;
    let (helpfile, helpcontext) = match target {
        OleType(oletypedata) => {
            let helpfile = oletypedata.helpfile()?;
            if helpfile.is_empty() {
                return Err(Error::Custom(format!(
                    "no helpfile found for {}",
                    oletypedata.name
                )));
            }
            let helpcontext = oletypedata.helpcontext()?;
            (helpfile, Some(helpcontext))
        }
        OleMethod(olemethoddata) => {
            let helpfile = olemethoddata.helpfile()?;
            if helpfile.is_empty() {
                return Err(Error::Custom(format!(
                    "no helpfile found for {}",
                    olemethoddata.name()
                )));
            }
            let helpcontext = olemethoddata.helpcontext()?;
            (helpfile, Some(helpcontext))
        }
        HelpFile(helpfile) => (helpfile.to_str().unwrap().to_string(), helpcontext),
    };
    ole_show_help_(helpfile, helpcontext.unwrap_or(0) as usize)
}

fn ole_show_help_<S: AsRef<OsStr>>(helpfile: S, helpcontext: usize) -> Result<HWND> {
    let helpfile = helpfile.as_ref().to_wide_null();
    let pszfile = PCWSTR::from_raw(helpfile.as_ptr());
    let mut hwnd = unsafe {
        HtmlHelpW(
            GetDesktopWindow(),
            pszfile,
            HTML_HELP_COMMAND(0x0f),
            helpcontext,
        )
    };
    if hwnd.0 == 0 {
        hwnd = unsafe {
            HtmlHelpW(
                GetDesktopWindow(),
                pszfile,
                HTML_HELP_COMMAND(0),
                helpcontext,
            )
        };
    }
    Ok(hwnd)
}*/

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
            .filter_map(|m| {
                if m.invoke_kind() == "PROPERTYPUTREF" {
                    Some(m)
                } else {
                    None
                }
            })
            .collect();
        assert_eq!(res.len(), 1);
        assert_eq!(res[0].name(), "Item");
    }
}
