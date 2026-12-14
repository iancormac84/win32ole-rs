use std::ptr::{self, NonNull};

use windows::{
    Win32::System::{
        Com::{
            ITypeInfo, VAR_CONST, VAR_DISPATCH, VAR_PERINSTANCE, VAR_STATIC, VARDESC,
            VARFLAG_FHIDDEN, VARFLAG_FNONBROWSABLE, VARFLAG_FRESTRICTED, VARKIND,
        },
        Variant::VARIANT,
    },
    core::BSTR,
};

use crate::{
    error::Result,
    util::{guards::VarDescGuard, ole_typedesc2val},
    variant::OleVariant,
};

pub struct OleVariableData {
    typeinfo: ITypeInfo,
    name: String,
    var_desc: VarDescGuard,
}

impl OleVariableData {
    pub fn new<S: AsRef<str>>(
        typeinfo: &ITypeInfo,
        index: u32,
        name: S,
    ) -> Result<OleVariableData> {
        let var_desc = VarDescGuard::new(typeinfo.clone(), index)?;
        Ok(OleVariableData {
            typeinfo: typeinfo.clone(),
            name: name.as_ref().into(),
            var_desc,
        })
    }
    pub fn make<S: AsRef<str>>(
        typeinfo: &ITypeInfo,
        name: S,
        var_desc: NonNull<VARDESC>,
    ) -> OleVariableData {
        let var_desc = VarDescGuard::from_raw(typeinfo.clone(), var_desc);
        OleVariableData {
            typeinfo: typeinfo.clone(),
            name: name.as_ref().into(),
            var_desc,
        }
    }
    pub fn name(&self) -> &str {
        &self.name
    }
    pub fn variant(&self) -> *mut VARIANT {
        unsafe { self.var_desc.Anonymous.lpvarValue }
    }
    pub fn value(&self) -> Result<Option<OleVariant>> {
        if self.varkind() != VAR_CONST {
            return Ok(None);
        }
        let ptr = self.variant();
        if ptr.is_null() {
            return Ok(None);
        }
        Ok(Some(OleVariant::try_from(unsafe { &*ptr })?))
    }
    pub fn ole_type(&self) -> String {
        ole_typedesc2val(&self.typeinfo, &self.var_desc.elemdescVar.tdesc, None)
    }
    pub fn ole_type_detail(&self) -> Vec<String> {
        let mut typedetails = vec![];
        ole_typedesc2val(
            &self.typeinfo,
            &self.var_desc.elemdescVar.tdesc,
            Some(&mut typedetails),
        );
        typedetails
    }
    pub fn visible(&self) -> bool {
        self.var_desc.wVarFlags.0
            & (VARFLAG_FHIDDEN.0 | VARFLAG_FRESTRICTED.0 | VARFLAG_FNONBROWSABLE.0)
            == 0
    }
    pub fn variable_kind(&self) -> &str {
        match self.varkind() {
            VAR_PERINSTANCE => "PERINSTANCE",
            VAR_STATIC => "STATIC",
            VAR_CONST => "CONSTANT",
            VAR_DISPATCH => "DISPATCH",
            _ => "UNKNOWN",
        }
    }
    pub fn varkind(&self) -> VARKIND {
        self.var_desc.varkind
    }
    pub fn member_id(&self) -> i32 {
        self.var_desc.memid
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
                self.var_desc.memid,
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
}



#[cfg(test)]
mod tests {
    #[test]
    fn test_win32ole_variable() {
        let ole_type = crate::OleTypeData::new(
            "Microsoft Shell Controls And Automation",
            "ShellSpecialFolderConstants",
        );
        assert!(ole_type.is_ok());
        let ole_type = ole_type.unwrap();

        let variables = ole_type.variables();
        let var = variables
            .iter()
            .filter_map(|v| {
                let v = v.as_ref().unwrap();
                if v.name() == "ssfDESKTOP" {
                    Some(v)
                } else {
                    None
                }
            })
            .take(1)
            .next()
            .unwrap();
        assert_eq!(var.ole_type(), "INT");
        assert_eq!(var.ole_type_detail(), ["INT"]);
        assert_eq!(var.variable_kind(), "CONSTANT");
        assert_eq!(var.varkind().0, 2);
        assert_eq!(var.value().unwrap(), Some(crate::variant::OleVariant::I4(0)));

        let ole_type1 =
            crate::OleTypeData::new("Microsoft Windows Installer Object Library", "Installer");
        assert!(ole_type1.is_ok());
        let ole_type1 = ole_type1.unwrap();
        let variables1 = ole_type1.variables();
        let var1 = variables1
            .iter()
            .filter_map(|v| {
                let v = v.as_ref().unwrap();
                if v.name() == "UILevel" { Some(v) } else { None }
            })
            .take(1)
            .next()
            .unwrap();
        assert_eq!(var1.ole_type(), "MsiUILevel");
        assert_eq!(var1.ole_type_detail(), ["USERDEFINED", "MsiUILevel"]);
        assert!(var1.visible());
        assert_eq!(var1.variable_kind(), "DISPATCH");
        assert_eq!(var1.varkind().0, 3);
    }
}
