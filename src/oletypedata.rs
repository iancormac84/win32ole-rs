use crate::{
    OleMethodData,
    error::{Error, OleError, Result},
    olemethoddata::ole_methods_from_typeinfo,
    oletypelibdata::typelib_file,
    olevariabledata::OleVariableData,
    types::{ReferencedTypes, Variables},
    util::{guards::TypeAttrGuard, ole_docinfo_from_type, ole_initialized, ole_typedesc2val},
};
use std::ptr;
use windows::{
    Win32::System::{
        Com::*,
        Ole::{LoadTypeLibEx, REGKIND_NONE, TYPEFLAG_FHIDDEN, TYPEFLAG_FRESTRICTED},
    },
    core::{BSTR, GUID, HSTRING},
};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OleTypeKind {
    Enum,
    Record,
    Module,
    Interface,
    Dispatch,
    Class,
    Alias,
    Union,
    Max,
}

impl OleTypeKind {
    pub fn as_str(&self) -> &'static str {
        match self {
            OleTypeKind::Enum => "Enum",
            OleTypeKind::Record => "Record",
            OleTypeKind::Module => "Module",
            OleTypeKind::Interface => "Interface",
            OleTypeKind::Dispatch => "Dispatch",
            OleTypeKind::Class => "Class",
            OleTypeKind::Alias => "Alias",
            OleTypeKind::Union => "Union",
            OleTypeKind::Max => "Max",
        }
    }
}

impl std::fmt::Display for OleTypeKind {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(self.as_str())
    }
}

impl AsRef<str> for OleTypeKind {
    fn as_ref(&self) -> &str {
        self.as_str()
    }
}

impl PartialEq<&str> for OleTypeKind {
    fn eq(&self, other: &&str) -> bool {
        self.as_str() == *other
    }
}

impl PartialEq<str> for OleTypeKind {
    fn eq(&self, other: &str) -> bool {
        self.as_str() == other
    }
}

pub struct OleTypeData {
    typeinfo: ITypeInfo,
    name: String,
    type_attr: TypeAttrGuard,
}

impl OleTypeData {
    pub fn new<S: AsRef<str>>(typelib: S, oleclass: S) -> Result<OleTypeData> {
        ole_initialized();
        let file = typelib_file(&typelib)?;
        let file_hstring = HSTRING::from(file.as_path());
        let result = unsafe { LoadTypeLibEx(&file_hstring, REGKIND_NONE) };
        match result {
            Err(err) => Err(Error::Windows(err)),
            Ok(typelib_iface) => {
                let maybe_typedata = oleclass_from_typelib(&typelib_iface, &oleclass)?;
                match maybe_typedata {
                    Some(typedata) => Ok(typedata),
                    None => Err(Error::Custom(format!(
                        "`{}` not found in `{}`",
                        oleclass.as_ref(),
                        typelib.as_ref()
                    ))),
                }
            }
        }
    }
    pub fn make<S: AsRef<str>>(typeinfo: ITypeInfo, name: S) -> Result<OleTypeData> {
        let type_attr = TypeAttrGuard::new(typeinfo.clone())?;

        Ok(OleTypeData {
            typeinfo,
            name: name.as_ref().to_string(),
            type_attr,
        })
    }
    pub fn from_typeinfo(typeinfo: ITypeInfo) -> windows::core::Result<OleTypeData> {
        let mut name = BSTR::default();
        unsafe {
            typeinfo.GetDocumentation(-1, Some(&mut name), None, ptr::null_mut(), None)
        }?;
        let name = String::try_from(name)?;
        let type_attr = TypeAttrGuard::new(typeinfo.clone())?;

        Ok(OleTypeData {
            typeinfo,
            name,
            type_attr,
        })
    }
    pub fn typeinfo(&self) -> &ITypeInfo {
        &self.typeinfo
    }
    pub fn attribs(&self) -> &TYPEATTR {
        &self.type_attr
    }
    pub fn get_documentation(&self) -> Result<(String, String, u32, String)> {
        let mut strname = BSTR::default();
        let mut strdocstring = BSTR::default();
        let mut whelpcontext = 0;
        let mut strhelpfile = BSTR::default();
        ole_docinfo_from_type(
            &self.typeinfo,
            Some(&mut strname),
            Some(&mut strdocstring),
            &mut whelpcontext,
            Some(&mut strhelpfile),
        )?;
        Ok((
            String::try_from(strname)?,
            String::try_from(strdocstring)?,
            whelpcontext,
            String::try_from(strhelpfile)?,
        ))
    }
    pub fn helpstring(&self) -> Result<String> {
        let mut helpstring = BSTR::default();
        ole_docinfo_from_type(
            &self.typeinfo,
            None,
            Some(&mut helpstring),
            ptr::null_mut(),
            None,
        )?;
        Ok(String::try_from(helpstring)?)
    }
    pub fn helpfile(&self) -> Result<String> {
        let mut helpfile = BSTR::default();
        ole_docinfo_from_type(
            &self.typeinfo,
            None,
            None,
            ptr::null_mut(),
            Some(&mut helpfile),
        )?;
        Ok(String::try_from(helpfile)?)
    }
    pub fn helpcontext(&self) -> Result<u32> {
        let mut helpcontext = 0;
        ole_docinfo_from_type(
            &self.typeinfo,
            None,
            None,
            &mut helpcontext,
            None,
        )?;
        Ok(helpcontext)
    }
    pub fn major_version(&self) -> u16 {
        self.type_attr.wMajorVerNum
    }
    pub fn minor_version(&self) -> u16 {
        self.type_attr.wMinorVerNum
    }
    pub fn typekind(&self) -> TYPEKIND {
        self.type_attr.typekind
    }
    pub fn ole_type(&self) -> OleTypeKind {
        match self.type_attr.typekind {
            TKIND_ENUM => OleTypeKind::Enum,
            TKIND_RECORD => OleTypeKind::Record,
            TKIND_MODULE => OleTypeKind::Module,
            TKIND_INTERFACE => OleTypeKind::Interface,
            TKIND_DISPATCH => OleTypeKind::Dispatch,
            TKIND_COCLASS => OleTypeKind::Class,
            TKIND_ALIAS => OleTypeKind::Alias,
            TKIND_UNION => OleTypeKind::Union,
            TKIND_MAX => OleTypeKind::Max,
            kind => panic!("{:?} has no WINAPI raw representation", kind),
        }
    }
    pub fn guid(&self) -> GUID {
        self.type_attr.guid
    }
    pub fn guid_str(&self) -> String {
        let mut buffer = [0u16; 80];
        let len = unsafe { StringFromGUID2(&self.type_attr.guid, &mut buffer) };
        if len > 3 {
            String::from_utf16_lossy(&buffer[..(len as usize - 1)])
        } else {
            unreachable!("StringFromGUID2 failed to convert GUID to string");
        }
    }
    pub fn progid(&self) -> Result<String> {
        let result = unsafe { ProgIDFromCLSID(&self.guid())? };
        let progid = unsafe { result.to_string() };
        unsafe { windows::Win32::System::Com::CoTaskMemFree(Some(result.0 as *const _)) };
        Ok(progid?)
    }
    pub fn visible(&self) -> bool {
        let typeflags = self.type_attr.wTypeFlags;
        typeflags & ((TYPEFLAG_FHIDDEN.0 | TYPEFLAG_FRESTRICTED.0) as u16) == 0
    }
    pub fn variables(&self) -> Vec<Result<OleVariableData>> {
        let vars = Variables::new(self.typeinfo(), self.attribs());
        vars.collect()
    }
    pub fn src_type(&self) -> Option<String> {
        if self.type_attr.typekind != TKIND_ALIAS {
            return None;
        }

        Some(ole_typedesc2val(
            &self.typeinfo,
            &self.type_attr.tdescAlias,
            None,
        ))
    }
    pub fn ole_methods(&self) -> Result<Vec<OleMethodData>> {
        ole_methods_from_typeinfo(
            self.typeinfo.clone(),
            INVOKEKIND(
                INVOKE_FUNC.0
                    | INVOKE_PROPERTYGET.0
                    | INVOKE_PROPERTYPUT.0
                    | INVOKE_PROPERTYPUTREF.0,
            ),
        )
    }
    fn ole_type_impl_ole_types(&self, implflags: IMPLTYPEFLAGS) -> Result<Vec<OleTypeData>> {
        let mut types = vec![];

        let referenced_types = ReferencedTypes::from_type(self);
        for referenced_type in referenced_types.flatten() {
            if referenced_type.matches(implflags)
                && let Ok(type_) = OleTypeData::try_from(referenced_type.into_typeinfo())
            {
                types.push(type_);
            }
        }

        Ok(types)
    }
    pub fn implemented_ole_types(&self) -> Result<Vec<OleTypeData>> {
        self.ole_type_impl_ole_types(IMPLTYPEFLAGS(0))
    }
    pub fn source_ole_types(&self) -> Result<Vec<OleTypeData>> {
        self.ole_type_impl_ole_types(IMPLTYPEFLAG_FSOURCE)
    }
    pub fn default_event_sources(&self) -> Result<Vec<OleTypeData>> {
        self.ole_type_impl_ole_types(IMPLTYPEFLAG_FSOURCE | IMPLTYPEFLAG_FDEFAULT)
    }
    pub fn default_ole_types(&self) -> Result<Vec<OleTypeData>> {
        self.ole_type_impl_ole_types(IMPLTYPEFLAG_FDEFAULT)
    }
    pub fn name(&self) -> &str {
        &self.name
    }
    pub fn get_ref_type_info(&self, ref_type: u32) -> Result<OleTypeData> {
        let ref_type_info = unsafe { self.typeinfo.GetRefTypeInfo(ref_type)? };

        OleTypeData::try_from(ref_type_info)
    }
    pub fn get_interface_of_dispinterface(&self) -> Result<OleTypeData> {
        let ref_type = unsafe { self.typeinfo.GetRefTypeOfImplType((-1i32) as u32)? };
        let typeinfo = unsafe { self.typeinfo.GetRefTypeInfo(ref_type)? };
        OleTypeData::try_from(typeinfo)
    }
    pub fn num_impl_types(&self) -> u16 {
        self.type_attr.cImplTypes
    }
    pub fn num_funcs(&self) -> u16 {
        self.type_attr.cFuncs
    }
    pub fn num_variables(&self) -> u16 {
        self.type_attr.cVars
    }
}



impl TryFrom<ITypeInfo> for OleTypeData {
    type Error = Error;

    fn try_from(typeinfo: ITypeInfo) -> Result<OleTypeData> {
        let mut index = 0;
        let mut typelib = None;
        let result = unsafe { typeinfo.GetContainingTypeLib(&mut typelib, &mut index) };
        if let Err(error) = result {
            return Err(OleError::interface(
                error,
                "failed to GetContainingTypeLib from ITypeInfo",
            )
            .into());
        }
        let typelib = typelib.unwrap();
        let mut bstr = BSTR::default();
        let result = unsafe {
            typelib.GetDocumentation(index as i32, Some(&mut bstr), None, ptr::null_mut(), None)
        };
        if let Err(error) = result {
            return Err(
                OleError::interface(error, "failed to GetDocumentation from ITypeLib").into(),
            );
        }
        let type_attr = TypeAttrGuard::new(typeinfo.clone())?;

        Ok(OleTypeData {
            typeinfo,
            name: String::try_from(bstr)?,
            type_attr,
        })
    }
}

fn oleclass_from_typelib<P: AsRef<str>>(
    typelib: &ITypeLib,
    oleclass: P,
) -> Result<Option<OleTypeData>> {
    let oleclass = oleclass.as_ref();
    let target = HSTRING::from(oleclass);
    let count = unsafe { typelib.GetTypeInfoCount() };
    for idx in 0..count {
        let mut bstrname = BSTR::default();
        let doc_res = unsafe {
            typelib.GetDocumentation(idx as i32, Some(&mut bstrname), None, ptr::null_mut(), None)
        };
        if doc_res.is_ok() && *target == *bstrname {
            let typeinfo = unsafe { typelib.GetTypeInfo(idx)? };
            let type_attr = TypeAttrGuard::new(typeinfo.clone())?;

            return Ok(Some(OleTypeData {
                typeinfo,
                name: oleclass.to_owned(),
                type_attr,
            }));
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    #[test]
    fn test_initialize() {
        let ole_type = super::OleTypeData::new("Microsoft Shell Controls And Automation", "Shell");
        assert!(ole_type.is_ok());
        let ole_type = ole_type.unwrap();
        assert_eq!(ole_type.name, "Shell");
        assert_eq!(ole_type.ole_type(), "Class");
        assert_eq!(
            ole_type.guid_str(),
            "{13709620-C279-11CE-A49E-444553540000}"
        );
        assert_eq!(ole_type.progid().unwrap(), "Shell.Application.1");
        assert!(ole_type.visible());
        assert_eq!(ole_type.major_version(), 0);
        assert_eq!(ole_type.minor_version(), 0);
        assert_eq!(ole_type.typekind().0, 5);
        assert_eq!(
            ole_type.helpstring().unwrap(),
            "Shell Object Type Information"
        );
        assert_eq!(ole_type.src_type(), None);
        assert_eq!(ole_type.helpfile().unwrap(), "");
        assert_eq!(ole_type.helpcontext().unwrap(), 0);
        assert!(ole_type.variables().is_empty());
        assert!(
            ole_type
                .ole_methods()
                .unwrap()
                .iter()
                .any(|m| m.name() == "NameSpace")
        );

        let ole_type2 = super::OleTypeData::new("{13709620-C279-11CE-A49E-444553540000}", "Shell");
        assert!(ole_type2.is_ok());
        let ole_type2 = ole_type2.unwrap();
        assert_eq!(ole_type.name, ole_type2.name);
        assert_eq!(ole_type.ole_type(), ole_type2.ole_type());
        assert_eq!(ole_type.guid_str(), ole_type2.guid_str());
        assert_eq!(ole_type.progid().unwrap(), ole_type2.progid().unwrap());
        assert_eq!(ole_type.visible(), ole_type2.visible());
        assert_eq!(ole_type.major_version(), ole_type2.major_version());
        assert_eq!(ole_type.minor_version(), ole_type2.minor_version());
        assert_eq!(ole_type.typekind(), ole_type2.typekind());
        assert_eq!(
            ole_type.helpstring().unwrap(),
            ole_type2.helpstring().unwrap()
        );
        assert_eq!(ole_type.src_type(), ole_type2.src_type());
        assert_eq!(ole_type.helpfile().unwrap(), ole_type2.helpfile().unwrap());
        assert_eq!(
            ole_type.helpcontext().unwrap(),
            ole_type2.helpcontext().unwrap()
        );
        assert_eq!(ole_type.variables().len(), ole_type2.variables().len());
        assert_eq!(
            ole_type.ole_methods().unwrap()[0].name(),
            ole_type2.ole_methods().unwrap()[0].name()
        );
        //assert_eq!(ole_type.typelib().name, ole_type2.ole_typelib().name);
        assert_eq!(
            ole_type.implemented_ole_types().unwrap().len(),
            ole_type2.implemented_ole_types().unwrap().len()
        );
    }
}
