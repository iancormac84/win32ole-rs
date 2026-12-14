use std::{collections::HashMap, ffi::c_void, mem::ManuallyDrop, ptr};

use windows::{
    Win32::System::{
        Com::{ITypeInfo, ITypeLib, TKIND_RECORD},
        Ole::{GetRecordInfoFromTypeInfo, IRecordInfo, LoadTypeLibEx, REGKIND_NONE},
        Variant::{VARIANT, VT_RECORD},
    },
    core::{BSTR, GUID, HSTRING},
};

use crate::{
    error::{Error, Result},
    ole_initialized,
    oletypelibdata::typelib_file,
    util::guards::{TypeAttrGuard, VariantGuard},
    variant::OleVariant,
};

pub struct OleRecordData {
    record_info: IRecordInfo,
    data: *mut c_void,
}

impl OleRecordData {
    pub fn new<S: AsRef<str>>(typelib: S, record_name: S) -> Result<Self> {
        ole_initialized();
        let file = typelib_file(&typelib)?;
        let file_hstring = HSTRING::from(file.as_path());
        let tlib = unsafe { LoadTypeLibEx(&file_hstring, REGKIND_NONE)? };
        Self::from_typelib(&tlib, record_name.as_ref())
    }

    pub fn from_typelib(typelib: &ITypeLib, record_name: &str) -> Result<Self> {
        let target = HSTRING::from(record_name);
        let count = unsafe { typelib.GetTypeInfoCount() };
        for idx in 0..count {
            let mut bstrname = BSTR::default();
            if unsafe {
                typelib.GetDocumentation(idx as i32, Some(&mut bstrname), None, ptr::null_mut(), None)
            }
            .is_ok()
                && *target == *bstrname
            {
                let typeinfo = unsafe { typelib.GetTypeInfo(idx)? };
                return Self::from_typeinfo(&typeinfo);
            }
        }
        Err(Error::Custom(format!("record `{record_name}` not found in type library")))
    }

    pub fn from_typeinfo(typeinfo: &ITypeInfo) -> Result<Self> {
        let attr = TypeAttrGuard::new(typeinfo.clone())?;
        if attr.typekind != TKIND_RECORD {
            return Err(Error::Custom(format!(
                "expected TKIND_RECORD, found {:?}",
                attr.typekind
            )));
        }
        let record_info = unsafe { GetRecordInfoFromTypeInfo(typeinfo)? };
        Self::from_record_info(record_info)
    }

    pub fn from_record_info(record_info: IRecordInfo) -> Result<Self> {
        let data = unsafe { record_info.RecordCreate() };
        if data.is_null() {
            return Err(Error::Custom("IRecordInfo::RecordCreate returned null".into()));
        }
        Ok(Self { record_info, data })
    }

    /// # Safety
    /// `pv_record` must point to a valid, initialized COM record described by `record_info`.
    pub unsafe fn from_raw_borrowed(record_info: IRecordInfo, pv_record: *const c_void) -> Result<Self> {
        if pv_record.is_null() {
            return Err(Error::Custom("null pvRecord pointer".into()));
        }
        let mut copy = ptr::null_mut();
        unsafe { record_info.RecordCreateCopy(pv_record, &mut copy)? };
        Ok(Self {
            record_info,
            data: copy,
        })
    }

    pub fn record_info(&self) -> &IRecordInfo {
        &self.record_info
    }

    pub fn as_ptr(&self) -> *mut c_void {
        self.data
    }

    pub fn typename(&self) -> Result<String> {
        let name = unsafe { self.record_info.GetName()? };
        Ok(String::try_from(name)?)
    }

    pub fn guid(&self) -> Result<GUID> {
        Ok(unsafe { self.record_info.GetGuid()? })
    }

    pub fn size(&self) -> Result<u32> {
        Ok(unsafe { self.record_info.GetSize()? })
    }

    pub fn field_names(&self) -> Result<Vec<String>> {
        let mut count: u32 = 0;
        unsafe { self.record_info.GetFieldNames(&mut count, ptr::null_mut())? };
        if count == 0 {
            return Ok(vec![]);
        }
        let mut bstrs = vec![BSTR::default(); count as usize];
        unsafe { self.record_info.GetFieldNames(&mut count, bstrs.as_mut_ptr())? };
        bstrs[..count as usize]
            .iter()
            .map(|b| String::try_from(b).map_err(Into::into))
            .collect()
    }

    pub fn get_field(&self, name: &str) -> Result<OleVariant> {
        let field_name = HSTRING::from(name);
        let raw_val = VariantGuard::new(unsafe { self.record_info.GetField(self.data, &field_name)? });
        OleVariant::try_from(&*raw_val)
    }

    pub fn get_field_as<T>(&self, name: &str) -> Result<T>
    where
        T: TryFrom<OleVariant, Error = Error>,
    {
        T::try_from(self.get_field(name)?)
    }

    pub fn put_field(&mut self, name: &str, value: &OleVariant) -> Result<()> {
        let field_name = HSTRING::from(name);
        let raw_val = VariantGuard::new(VARIANT::try_from(value)?);
        unsafe {
            self.record_info.PutField(
                windows::Win32::System::Com::INVOKE_PROPERTYPUT.0 as u32,
                self.data,
                &field_name,
                &*raw_val,
            )?
        };
        Ok(())
    }

    pub fn fields(&self) -> Result<HashMap<String, OleVariant>> {
        let names = self.field_names()?;
        let mut map = HashMap::with_capacity(names.len());
        for name in names {
            let val = self.get_field(&name)?;
            map.insert(name, val);
        }
        Ok(map)
    }
}

impl Clone for OleRecordData {
    fn clone(&self) -> Self {
        let mut copy = ptr::null_mut();
        unsafe {
            self.record_info
                .RecordCreateCopy(self.data, &mut copy)
                .expect("IRecordInfo::RecordCreateCopy failed");
        }
        Self {
            record_info: self.record_info.clone(),
            data: copy,
        }
    }
}

impl PartialEq for OleRecordData {
    fn eq(&self, other: &Self) -> bool {
        self.guid().ok() == other.guid().ok() && self.fields().ok() == other.fields().ok()
    }
}

impl std::fmt::Debug for OleRecordData {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("OleRecordData")
            .field("typename", &self.typename().unwrap_or_default())
            .field("fields", &self.fields().unwrap_or_default())
            .finish()
    }
}

impl Drop for OleRecordData {
    fn drop(&mut self) {
        if !self.data.is_null() {
            let _ = unsafe { self.record_info.RecordDestroy(self.data) };
        }
    }
}

impl TryFrom<&OleRecordData> for VARIANT {
    type Error = Error;

    fn try_from(rec: &OleRecordData) -> Result<Self> {
        let mut copy = ptr::null_mut();
        unsafe { rec.record_info.RecordCreateCopy(rec.data, &mut copy)? };
        let mut out = VARIANT::default();
        unsafe {
            let inner = &mut *out.Anonymous.Anonymous;
            inner.vt = VT_RECORD;
            (*inner.Anonymous.Anonymous).pvRecord = copy;
            (*inner.Anonymous.Anonymous).pRecInfo =
                ManuallyDrop::new(Some(rec.record_info.clone()));
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::System::Variant::VariantClear;

    fn find_any_registered_record() -> Option<OleRecordData> {
        let tlibs = crate::typelibs().ok()?;
        for tlib_res in tlibs.into_iter().flatten() {
            for t in tlib_res.ole_types().into_iter().flatten() {
                if t.ole_type() == "Record"
                    && let Ok(rec) = OleRecordData::from_typeinfo(t.typeinfo())
                    && let Ok(names) = rec.field_names()
                    && !names.is_empty()
                {
                    return Some(rec);
                }
            }
        }
        None
    }

    #[test]
    fn test_olerecorddata_lifecycle_and_variant_roundtrip() {
        assert!(OleRecordData::new("Microsoft Shell Controls And Automation", "Shell").is_err());
        assert!(
            OleRecordData::new(
                "Microsoft Shell Controls And Automation",
                "NonExistentRecord"
            )
            .is_err()
        );

        if let Some(mut rec) = find_any_registered_record() {
            assert!(!rec.typename().unwrap().is_empty());
            assert!(rec.size().unwrap() > 0);
            let names = rec.field_names().unwrap();
            assert!(!names.is_empty());

            let initial_fields = rec.fields().unwrap();
            assert_eq!(initial_fields.len(), names.len());

            let first_field = &names[0];
            let orig_val = rec.get_field(first_field).unwrap();
            rec.put_field(first_field, &orig_val).unwrap();
            assert_eq!(rec.get_field(first_field).unwrap(), orig_val);

            let cloned = rec.clone();
            assert_eq!(rec, cloned);

            let as_var = OleVariant::Record(rec);
            let mut raw = VARIANT::try_from(&as_var).unwrap();
            let roundtrip = OleVariant::try_from(&raw).unwrap();
            unsafe { VariantClear(&mut raw).unwrap() };
            assert_eq!(roundtrip, as_var);
        }
    }
}
