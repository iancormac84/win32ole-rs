use std::ptr::{self, NonNull};

use windows::{Win32::System::Com::*, core::BSTR};

use crate::{
    OleTypeData,
    olevariabledata::OleVariableData,
    util::guards::{FuncDescGuard, TypeAttrGuard},
};

pub struct TypeInfos<'a> {
    typelib: &'a ITypeLib,
    count: u32,
    index: u32,
}

impl<'a> From<&'a ITypeLib> for TypeInfos<'a> {
    fn from(typelib: &'a ITypeLib) -> Self {
        TypeInfos {
            typelib,
            count: unsafe { typelib.GetTypeInfoCount() },
            index: 0,
        }
    }
}

impl<'a> Iterator for TypeInfos<'a> {
    type Item = std::result::Result<ITypeInfo, windows::core::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.index == self.count {
            return None;
        }

        let result = unsafe { self.typelib.GetTypeInfo(self.index) };
        self.index += 1;
        Some(result)
    }
}

pub struct OleClassNames<'a> {
    typelib: &'a ITypeLib,
    count: u32,
    index: u32,
}

impl<'a> From<&'a ITypeLib> for OleClassNames<'a> {
    fn from(typelib: &'a ITypeLib) -> Self {
        OleClassNames {
            typelib,
            count: unsafe { typelib.GetTypeInfoCount() },
            index: 0,
        }
    }
}

impl<'a> Iterator for OleClassNames<'a> {
    type Item = std::result::Result<String, windows::core::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.index == self.count {
            return None;
        }

        let mut bstrname = BSTR::default();
        let result = unsafe {
            self.typelib.GetDocumentation(
                self.index as i32,
                Some(&mut bstrname),
                None,
                ptr::null_mut(),
                None,
            )
        };
        self.index += 1;
        if let Err(error) = result {
            Some(Err(error))
        } else {
            Some(String::try_from(bstrname).map_err(|e| e.into()))
        }
    }
}

#[derive(Debug)]
pub struct TypeImplDesc {
    typeinfo: ITypeInfo,
    index: u32,
    impl_type_flags: IMPLTYPEFLAGS,
}
impl TypeImplDesc {
    pub fn new(typeinfo: ITypeInfo, index: u32, impl_type_flags: IMPLTYPEFLAGS) -> Self {
        TypeImplDesc {
            typeinfo,
            index,
            impl_type_flags,
        }
    }
    pub fn into_typeinfo(self) -> ITypeInfo {
        self.typeinfo
    }
    pub fn is_source(&self) -> bool {
        (self.impl_type_flags & IMPLTYPEFLAG_FSOURCE).0 != 0
    }
    pub fn matches(&self, flags: IMPLTYPEFLAGS) -> bool {
        (self.impl_type_flags & flags) == flags
    }
    pub fn method_name(&self) -> windows::core::Result<String> {
        let funcdesc = FuncDescGuard::new(self.typeinfo.clone(), self.index)?;
        let mut bstrname = BSTR::default();
        unsafe {
            self.typeinfo.GetDocumentation(
                funcdesc.memid,
                Some(&mut bstrname),
                None,
                ptr::null_mut(),
                None,
            )?;
        }
        Ok(String::try_from(bstrname)?)
    }
}

pub struct ReferencedTypes<'a> {
    typeinfo: &'a ITypeInfo,
    count: u16,
    index: u16,
    method_index: u32,
}

impl<'a> ReferencedTypes<'a> {
    pub fn new(typeinfo: &'a ITypeInfo, attributes: &TYPEATTR, method_index: u32) -> Self {
        ReferencedTypes {
            typeinfo,
            count: attributes.cImplTypes,
            index: 0,
            method_index,
        }
    }
    pub fn from_type(ole_type: &'a OleTypeData) -> Self {
        ReferencedTypes::new(ole_type.typeinfo(), ole_type.attribs(), 0)
    }
}

impl<'a> Iterator for ReferencedTypes<'a> {
    type Item = Result<TypeImplDesc, windows::core::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.index == self.count {
            return None;
        }

        unsafe {
            let impl_type_flags = self.typeinfo.GetImplTypeFlags(self.index as u32);
            let Ok(impl_type_flags) = impl_type_flags else {
                let impl_type_flags_err = impl_type_flags.unwrap_err();
                self.index += 1;
                return Some(Err(impl_type_flags_err));
            };
            let ref_type = self.typeinfo.GetRefTypeOfImplType(self.index as u32);
            let Ok(ref_type) = ref_type else {
                self.index += 1;
                return Some(Err(ref_type.unwrap_err()));
            };
            let ref_type_info = self.typeinfo.GetRefTypeInfo(ref_type);
            let Ok(ref_type_info) = ref_type_info else {
                self.index += 1;
                return Some(Err(ref_type_info.unwrap_err()));
            };

            self.index += 1;

            Some(Ok(TypeImplDesc::new(
                ref_type_info,
                self.method_index,
                impl_type_flags,
            )))
        }
    }
}

pub struct Method {
    typeinfo: ITypeInfo,
    func_desc: FuncDescGuard,
    bstrname: BSTR,
    index: u16,
}

impl Method {
    pub fn name(&self) -> &BSTR {
        &self.bstrname
    }
    pub fn deconstruct(self) -> (ITypeInfo, FuncDescGuard, BSTR, u16) {
        (self.typeinfo, self.func_desc, self.bstrname, self.index)
    }
    pub fn invkind_matches(&self, mask: INVOKEKIND) -> bool {
        (self.func_desc.invkind.0 & mask.0) != 0
    }
}

pub struct Methods<'a> {
    typeinfo: &'a ITypeInfo,
    _type_attr: TypeAttrGuard,
    count: u16,
    index: u16,
}

impl<'a> Methods<'a> {
    pub fn new(typeinfo: &'a ITypeInfo) -> windows::core::Result<Self> {
        let type_attr = TypeAttrGuard::new(typeinfo.clone())?;
        let count = type_attr.cFuncs;
        Ok(Methods {
            typeinfo,
            _type_attr: type_attr,
            count,
            index: 0,
        })
    }
}

impl<'a> Iterator for Methods<'a> {
    type Item = Result<Method, windows::core::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.index == self.count {
            return None;
        }

        let old_index = self.index;
        self.index += 1;
        let funcdesc = match FuncDescGuard::new(self.typeinfo.clone(), u32::from(old_index)) {
            Ok(fd) => fd,
            Err(err) => return Some(Err(err)),
        };
        let mut bstrname = BSTR::default();
        if let Err(error) = unsafe {
            self.typeinfo.GetDocumentation(
                funcdesc.memid,
                Some(&mut bstrname),
                None,
                ptr::null_mut(),
                None,
            )
        } {
            Some(Err(error))
        } else {
            Some(Ok(Method {
                typeinfo: self.typeinfo.clone(),
                func_desc: funcdesc,
                bstrname,
                index: old_index,
            }))
        }
    }
}



pub struct Variables<'a> {
    typeinfo: &'a ITypeInfo,
    count: u16,
    index: u16,
}

impl<'a> Variables<'a> {
    pub fn new(typeinfo: &'a ITypeInfo, attributes: &TYPEATTR) -> Self {
        Variables {
            typeinfo,
            count: attributes.cVars,
            index: 0,
        }
    }
}

impl<'a> Iterator for Variables<'a> {
    type Item = Result<OleVariableData, crate::error::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.index >= self.count {
            return None;
        }

        let var_desc = unsafe { self.typeinfo.GetVarDesc(self.index as u32) };
        let Ok(var_desc) = var_desc else {
            self.index += 1;
            return Some(Err(var_desc.unwrap_err().into()));
        };
        let mut rgbstrnames = [BSTR::default(); 1];
        let mut len = 0;
        let result = unsafe {
            self.typeinfo
                .GetNames((*var_desc).memid, &mut rgbstrnames, &mut len)
        };
        self.index += 1;
        if let Err(error) = result {
            unsafe { self.typeinfo.ReleaseVarDesc(var_desc) };
            Some(Err(error.into()))
        } else {
            let name = match String::try_from(&rgbstrnames[0]) {
                Ok(name) => name,
                Err(error) => {
                    unsafe { self.typeinfo.ReleaseVarDesc(var_desc) };
                    return Some(Err(error.into()));
                }
            };
            let var_desc = NonNull::new(var_desc).unwrap();
            Some(Ok(OleVariableData::make(self.typeinfo, name, var_desc)))
        }
    }
}

pub struct Parents<'a>(ReferencedTypes<'a>);

impl<'a> Parents<'a> {
    pub fn new(typeinfo: &'a ITypeInfo, attributes: &TYPEATTR) -> Self {
        Parents(ReferencedTypes::new(typeinfo, attributes, 0))
    }
}

impl<'a> Iterator for Parents<'a> {
    type Item = Result<OleTypeData, windows::core::Error>;

    fn next(&mut self) -> Option<Self::Item> {
        self.0
            .next()
            .map(|res| res.and_then(|desc| OleTypeData::from_typeinfo(desc.into_typeinfo())))
    }
}
