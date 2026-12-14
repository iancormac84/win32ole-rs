use crate::{
    OleTypeData,
    error::Result,
    oleparamdata::OleParamData,
    types::{Methods, Parents, ReferencedTypes},
    util::{
        guards::{FuncDescGuard, TypeAttrGuard},
        ole_docinfo_from_type, ole_typedesc2val,
    },
};
use std::ptr;
use windows::{
    Win32::System::{Com::*, Variant::VARENUM},
    core::{BSTR, HSTRING},
};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum InvokeKind {
    Property,
    PropertyGet,
    PropertyPut,
    PropertyPutRef,
    Func,
    Unknown,
}

impl InvokeKind {
    pub fn as_str(&self) -> &'static str {
        match self {
            InvokeKind::Property => "PROPERTY",
            InvokeKind::PropertyGet => "PROPERTYGET",
            InvokeKind::PropertyPut => "PROPERTYPUT",
            InvokeKind::PropertyPutRef => "PROPERTYPUTREF",
            InvokeKind::Func => "FUNC",
            InvokeKind::Unknown => "UNKNOWN",
        }
    }
}

impl std::fmt::Display for InvokeKind {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(self.as_str())
    }
}

impl AsRef<str> for InvokeKind {
    fn as_ref(&self) -> &str {
        self.as_str()
    }
}

impl PartialEq<&str> for InvokeKind {
    fn eq(&self, other: &&str) -> bool {
        self.as_str() == *other
    }
}

impl PartialEq<str> for InvokeKind {
    fn eq(&self, other: &str) -> bool {
        self.as_str() == other
    }
}

pub struct OleMethodData {
    owner_typeinfo: Option<ITypeInfo>,
    owner_type_attr: Option<TypeAttrGuard>,
    typeinfo: ITypeInfo,
    name: String,
    index: u32,
    func_desc: FuncDescGuard,
}

impl OleMethodData {
    pub fn new<S: AsRef<str>>(ole_type: &OleTypeData, name: S) -> Result<Option<OleMethodData>> {
        OleMethodData::from_typeinfo(ole_type.typeinfo().clone(), name)
    }
    pub fn from_typeinfo<S: AsRef<str>>(
        typeinfo: ITypeInfo,
        name: S,
    ) -> Result<Option<OleMethodData>> {
        let name = name.as_ref();
        let method = OleMethodData::maybe_find_and_create(None, &typeinfo, name)?;
        if method.is_some() {
            return Ok(method);
        }
        let type_attr = TypeAttrGuard::new(typeinfo.clone())?;
        let parents = Parents::new(&typeinfo, &type_attr);
        for parent in parents.flatten() {
            if let Ok(Some(method)) =
                OleMethodData::maybe_find_and_create(Some(&typeinfo), parent.typeinfo(), name)
            {
                return Ok(Some(method));
            }
        }

        Ok(None)
    }

    // This is pretty much the same as the Ruby implementation's ole_method_sub function.
    fn maybe_find_and_create(
        owner_typeinfo: Option<&ITypeInfo>,
        typeinfo: &ITypeInfo,
        name: &str,
    ) -> Result<Option<OleMethodData>> {
        let methods = Methods::new(typeinfo)?;

        let name_hstring = HSTRING::from(name);

        for method in methods.flatten() {
            if *name_hstring == **method.name() {
                let (typeinfo, func_desc, bstrname, method_index) = method.deconstruct();

                let owner_type_attr = owner_typeinfo
                    .map(|owner| TypeAttrGuard::new(owner.clone()))
                    .transpose()?;
                return Ok(Some(OleMethodData {
                    owner_typeinfo: owner_typeinfo.cloned(),
                    owner_type_attr,
                    typeinfo,
                    name: String::try_from(bstrname)?,
                    index: method_index as u32,
                    func_desc,
                }));
            }
        }

        Ok(None)
    }
    pub fn typeinfo(&self) -> &ITypeInfo {
        &self.typeinfo
    }
    fn docinfo(
        &self,
        name: Option<*mut BSTR>,
        helpstr: Option<*mut BSTR>,
        helpcontext: *mut u32,
        helpfile: Option<*mut BSTR>,
    ) -> Result<()> {
        unsafe {
            self.typeinfo.GetDocumentation(
                self.func_desc.memid,
                name,
                helpstr,
                helpcontext,
                helpfile,
            )?;
        }
        Ok(())
    }
    pub fn get_documentation(&self) -> Result<(String, String, u32, String)> {
        let mut strname = BSTR::default();
        let mut strdocstring = BSTR::default();
        let mut whelpcontext = 0;
        let mut strhelpfile = BSTR::default();
        self.docinfo(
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
        self.docinfo(None, Some(&mut helpstring), ptr::null_mut(), None)?;
        Ok(String::try_from(helpstring)?)
    }
    pub fn helpfile(&self) -> Result<String> {
        let mut helpfile = BSTR::default();
        self.docinfo(None, None, ptr::null_mut(), Some(&mut helpfile))?;
        Ok(String::try_from(helpfile)?)
    }
    pub fn helpcontext(&self) -> Result<u32> {
        let mut helpcontext = 0;
        self.docinfo(None, None, &mut helpcontext, None)?;
        Ok(helpcontext)
    }
    pub fn dispid(&self) -> i32 {
        self.func_desc.memid
    }
    pub fn return_type(&self) -> String {
        ole_typedesc2val(&self.typeinfo, self.return_type_desc(), None)
    }
    pub fn return_type_desc(&self) -> &TYPEDESC {
        &self.func_desc.elemdescFunc.tdesc
    }
    pub fn return_vtype(&self) -> VARENUM {
        self.func_desc.elemdescFunc.tdesc.vt
    }
    pub fn return_type_detail(&self) -> Vec<String> {
        let mut type_details = vec![];
        ole_typedesc2val(
            &self.typeinfo,
            self.return_type_desc(),
            Some(&mut type_details),
        );
        type_details
    }
    pub fn funckind(&self) -> FUNCKIND {
        self.func_desc.funckind
    }
    pub fn invkind(&self) -> INVOKEKIND {
        self.func_desc.invkind
    }
    pub fn invoke_kind(&self) -> InvokeKind {
        let invkind = self.invkind();
        if invkind.0 & INVOKE_PROPERTYGET.0 != 0 && invkind.0 & INVOKE_PROPERTYPUT.0 != 0 {
            InvokeKind::Property
        } else if invkind.0 & INVOKE_PROPERTYGET.0 != 0 {
            InvokeKind::PropertyGet
        } else if invkind.0 & INVOKE_PROPERTYPUT.0 != 0 {
            InvokeKind::PropertyPut
        } else if invkind.0 & INVOKE_PROPERTYPUTREF.0 != 0 {
            InvokeKind::PropertyPutRef
        } else if invkind.0 & INVOKE_FUNC.0 != 0 {
            InvokeKind::Func
        } else {
            InvokeKind::Unknown
        }
    }
    pub fn is_event(&self) -> bool {
        let (Some(owner_info), Some(owner_attr)) =
            (&self.owner_typeinfo, &self.owner_type_attr)
        else {
            return false;
        };
        if owner_attr.typekind != TKIND_COCLASS {
            return false;
        }
        let mut event = false;
        let referenced_types = ReferencedTypes::new(owner_info, owner_attr, self.index);
        for referenced_type in referenced_types.filter_map(|t| t.ok()) {
            if referenced_type.is_source() {
                let name = referenced_type.method_name();
                let Ok(name) = name else {
                    continue;
                };
                if name == self.name {
                    event = true;
                    break;
                }
            }
        }
        event
    }
    pub fn name(&self) -> &str {
        &self.name
    }
    pub fn index(&self) -> u32 {
        self.index
    }
    pub fn params(&self) -> Vec<Result<OleParamData>> {
        let cparams = self.func_desc.cParams;
        if cparams <= 0 {
            return vec![];
        }
        let cmaxnames = cparams as usize + 1;
        let mut bstrs = vec![BSTR::default(); cmaxnames];
        let mut len = 0;
        if unsafe {
            self.typeinfo
                .GetNames(self.func_desc.memid, &mut bstrs, &mut len)
        }
        .is_err()
        {
            return vec![];
        }

        (1..cmaxnames as u32)
            .map(|i| match String::try_from(&bstrs[i as usize]) {
                Err(error) => Err(error.into()),
                Ok(name) => OleParamData::make(self, self.index, i - 1, name),
            })
            .collect()
    }
    pub fn offset_vtbl(&self) -> Result<i16> {
        Ok(self.func_desc.oVft)
    }
    pub fn event_interface(&self) -> Result<Option<String>> {
        if self.is_event() {
            let mut name = BSTR::default();
            ole_docinfo_from_type(
                &self.typeinfo,
                Some(&mut name),
                None,
                ptr::null_mut(),
                None,
            )?;
            return Ok(Some(String::try_from(name)?));
        }
        Ok(None)
    }
    pub fn size_params(&self) -> i16 {
        self.func_desc.cParams
    }
    pub fn size_opt_params(&self) -> i16 {
        self.func_desc.cParamsOpt
    }
    pub fn desc(&self) -> &FUNCDESC {
        &self.func_desc
    }
    pub fn get_ref_type_info(&self, href: u32) -> Result<ITypeInfo> {
        Ok(unsafe { self.typeinfo.GetRefTypeInfo(href)? })
    }
}

pub(crate) fn ole_methods_from_typeinfo(
    typeinfo: ITypeInfo,
    mask: INVOKEKIND,
) -> Result<Vec<OleMethodData>> {
    let type_attr = TypeAttrGuard::new(typeinfo.clone())?;
    let mut methods = vec![];
    ole_methods_sub(None, &typeinfo, &mut methods, mask)?;
    let parents = Parents::new(&typeinfo, &type_attr);
    for parent in parents.filter_map(|t| t.ok()) {
        ole_methods_sub(Some(&typeinfo), parent.typeinfo(), &mut methods, mask)?;
    }
    Ok(methods)
}

fn ole_methods_sub(
    owner_typeinfo: Option<&ITypeInfo>,
    typeinfo: &ITypeInfo,
    methods: &mut Vec<OleMethodData>,
    mask: INVOKEKIND,
) -> Result<()> {
    let methods_iter = Methods::new(typeinfo)?;
    for method in methods_iter.flatten() {
        if method.invkind_matches(mask) {
            let owner_type_attr = owner_typeinfo
                .map(|owner| TypeAttrGuard::new(owner.clone()))
                .transpose()?;
            let (typeinfo, func_desc, bstrname, method_index) = method.deconstruct();
            methods.push(OleMethodData {
                owner_typeinfo: owner_typeinfo.cloned(),
                owner_type_attr,
                typeinfo,
                name: String::try_from(bstrname)?,
                index: method_index as u32,
                func_desc,
            });
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    #[test]
    fn test_win32ole_method() {
        let ole_type = super::OleTypeData::new("Microsoft Shell Controls And Automation", "Shell");
        assert!(ole_type.is_ok());
        let ole_type = ole_type.unwrap();

        let m_open = super::OleMethodData::new(&ole_type, "Open");
        assert!(m_open.is_ok());
        let m_open = m_open.unwrap();
        assert!(m_open.is_some());
        let m_open = m_open.unwrap();

        let m_namespace = super::OleMethodData::new(&ole_type, "NameSpace");
        assert!(m_namespace.is_ok());
        let m_namespace = m_namespace.unwrap();
        assert!(m_namespace.is_some());
        let m_namespace = m_namespace.unwrap();

        let m_parent = super::OleMethodData::new(&ole_type, "Parent");
        assert!(m_parent.is_ok());
        let m_parent = m_parent.unwrap();
        assert!(m_parent.is_some());
        let m_parent = m_parent.unwrap();

        let m_invoke = super::OleMethodData::new(&ole_type, "Invoke");
        assert!(m_invoke.is_ok());
        let m_invoke = m_invoke.unwrap();
        assert!(m_invoke.is_some());
        let m_invoke = m_invoke.unwrap();

        let m_browse_for_folder = super::OleMethodData::new(&ole_type, "BrowseForFolder");
        assert!(m_browse_for_folder.is_ok());
        let m_browse_for_folder = m_browse_for_folder.unwrap();
        assert!(m_browse_for_folder.is_some());
        let m_browse_for_folder = m_browse_for_folder.unwrap();

        let ole_type1 = super::OleTypeData::new("Microsoft Scripting Runtime", "File");
        assert!(ole_type1.is_ok());
        let ole_type1 = ole_type1.unwrap();

        let m_file_name = super::OleMethodData::new(&ole_type1, "Name");
        assert!(m_file_name.is_ok());
        let m_file_name = m_file_name.unwrap();
        assert!(m_file_name.is_some());
        let m_file_name = m_file_name.unwrap();

        assert_eq!(m_open.name(), "Open");

        assert_eq!(m_open.return_type(), "VOID");
        assert_eq!(m_namespace.return_type(), "Folder");

        assert_eq!(m_open.return_vtype().0, 24);
        assert_eq!(m_namespace.return_vtype().0, 26);

        assert_eq!(m_open.return_type_detail(), ["VOID"]);
        assert_eq!(
            m_namespace.return_type_detail(),
            ["PTR", "USERDEFINED", "Folder"]
        );

        assert_eq!(m_open.invoke_kind(), "FUNC");
        assert_eq!(m_namespace.invoke_kind(), "FUNC");
        assert_eq!(m_parent.invoke_kind(), "PROPERTYGET");

        assert_eq!(m_namespace.invkind().0, 1);
        assert_eq!(m_parent.invkind().0, 2);

        assert!(m_namespace.helpstring().is_ok());
        assert_eq!(
            m_namespace.helpstring().unwrap(),
            "Get special folder from ShellSpecialFolderConstants"
        );

        assert!(m_namespace.helpfile().is_ok());
        assert_eq!(m_namespace.helpfile().unwrap(), "");

        assert!(m_namespace.helpcontext().is_ok());
        assert_eq!(m_namespace.helpcontext().unwrap(), 0);
        assert!(m_file_name.helpcontext().is_ok());
        assert_eq!(m_file_name.helpcontext().unwrap(), 2181996);

        assert_eq!(m_namespace.dispid(), 1610743810);

        assert!(m_invoke.offset_vtbl().is_ok());
        assert_eq!(m_invoke.offset_vtbl().unwrap(), 48);

        assert_eq!(m_open.size_params(), 1);
        assert_eq!(m_browse_for_folder.size_params(), 4);

        assert_eq!(m_open.size_opt_params(), 0);
        assert_eq!(m_browse_for_folder.size_opt_params(), 1);

        assert_eq!(m_browse_for_folder.params().len(), 4);
        assert!(m_browse_for_folder.params().iter().all(|p| p.is_ok()));
    }

    #[test]
    fn test_win32ole_method_event() {
        let ole_type = super::OleTypeData::new("System Monitor Control", "SystemMonitor");
        assert!(ole_type.is_ok());
        let ole_type = ole_type.unwrap();
        let on_dbl_click = super::OleMethodData::new(&ole_type, "OnDblClick");
        assert!(on_dbl_click.is_ok());
        let on_dbl_click = on_dbl_click.unwrap();
        assert!(on_dbl_click.is_some());
        let on_dbl_click = on_dbl_click.unwrap();
        let ole_type1 = super::OleTypeData::new("Microsoft Shell Controls And Automation", "Shell");
        assert!(ole_type1.is_ok());
        let ole_type1 = ole_type1.unwrap();
        let namespace = super::OleMethodData::new(&ole_type1, "NameSpace");
        assert!(namespace.is_ok());
        let namespace = namespace.unwrap();
        assert!(namespace.is_some());
        let namespace = namespace.unwrap();
        let namespace_ei = namespace.event_interface();
        assert!(namespace_ei.is_ok());
        let namespace_ei = namespace_ei.unwrap();
        assert!(namespace_ei.is_none());
        assert!(on_dbl_click.is_event());
        let on_dbl_click_ei = on_dbl_click.event_interface();
        assert!(on_dbl_click_ei.is_ok());
        let on_dbl_click_ei = on_dbl_click_ei.unwrap();
        assert!(on_dbl_click_ei.is_some());
        let on_dbl_click_ei = on_dbl_click_ei.unwrap();
        assert_eq!(on_dbl_click_ei, "DISystemMonitorEvents");
    }
}
