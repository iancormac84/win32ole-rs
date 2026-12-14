use std::{ffi::c_void, mem::ManuallyDrop, ptr};

use windows::{
    Win32::{
        Foundation::{DECIMAL, VARIANT_BOOL, VARIANT_FALSE, VARIANT_TRUE},
        System::{
            Com::{CY, IDispatch, SAFEARRAY, SAFEARRAYBOUND},
            Ole::{
                SafeArrayCreate, SafeArrayDestroy, SafeArrayGetDim, SafeArrayGetLBound,
                SafeArrayGetUBound, SafeArrayLock, SafeArrayPtrOfIndex, SafeArrayPutElement,
                SafeArrayUnlock,
            },
            Variant::*,
        },
    },
    core::{BSTR, Error as WinError, HRESULT, IUnknown, Interface},
};

use crate::{
    OleData, OleRecordData,
    error::{Error, Result},
    util::guards::VariantGuard,
};

#[derive(Clone, Copy)]
pub struct OleDecimal(pub DECIMAL);

impl std::fmt::Debug for OleDecimal {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        unsafe {
            f.debug_struct("OleDecimal")
                .field("signscale", &self.0.Anonymous1.signscale)
                .field("Hi32", &self.0.Hi32)
                .field("Lo64", &self.0.Anonymous2.Lo64)
                .finish()
        }
    }
}

impl PartialEq for OleDecimal {
    fn eq(&self, other: &Self) -> bool {
        unsafe {
            self.0.Anonymous1.signscale == other.0.Anonymous1.signscale
                && self.0.Hi32 == other.0.Hi32
                && self.0.Anonymous2.Lo64 == other.0.Anonymous2.Lo64
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub enum OleVariant {
    Empty,
    Null,
    I1(i8),
    I2(i16),
    I4(i32),
    I8(i64),
    UI1(u8),
    UI2(u16),
    UI4(u32),
    UI8(u64),
    R4(f32),
    R8(f64),
    Bool(bool),
    Bstr(String),
    Date(f64),
    Cy(i64),
    Decimal(OleDecimal),
    Error(i32),
    Dispatch(IDispatch),
    Unknown(IUnknown),
    Record(OleRecordData),
    Array(Vec<OleVariant>),
}

impl OleVariant {
    pub fn into_oledata(self) -> Option<OleData> {
        match self {
            OleVariant::Dispatch(dispatch) => Some(OleData::from_dispatch(dispatch)),
            _ => None,
        }
    }

    pub fn change_type(&self, target_vt: VARENUM) -> Result<OleVariant> {
        let src = VariantGuard::new(VARIANT::try_from(self)?);
        let mut dst = VariantGuard::new(VARIANT::default());
        unsafe { VariantChangeType(dst.as_mut_ptr(), &*src, VAR_CHANGE_FLAGS(0), target_vt)? };
        OleVariant::try_from(&*dst)
    }

    pub fn get_element(&self, indices: &[usize]) -> Result<&OleVariant> {
        let mut cur = self;
        for &idx in indices {
            match cur {
                OleVariant::Array(items) => {
                    cur = items.get(idx).ok_or_else(|| {
                        Error::Custom(format!("SAFEARRAY index {idx} out of bounds"))
                    })?;
                }
                _ => return Err(Error::Custom("variant is not an array".into())),
            }
        }
        Ok(cur)
    }

    pub fn set_element(&mut self, indices: &[usize], value: OleVariant) -> Result<()> {
        let Some((&last, rest)) = indices.split_last() else {
            *self = value;
            return Ok(());
        };
        let mut cur = self;
        for &idx in rest {
            match cur {
                OleVariant::Array(items) => {
                    cur = items.get_mut(idx).ok_or_else(|| {
                        Error::Custom(format!("SAFEARRAY index {idx} out of bounds"))
                    })?;
                }
                _ => return Err(Error::Custom("variant is not an array".into())),
            }
        }
        match cur {
            OleVariant::Array(items) => {
                let slot = items.get_mut(last).ok_or_else(|| {
                    Error::Custom(format!("SAFEARRAY index {last} out of bounds"))
                })?;
                *slot = value;
                Ok(())
            }
            _ => Err(Error::Custom("variant is not an array".into())),
        }
    }
}

impl From<bool> for OleVariant {
    fn from(v: bool) -> Self {
        OleVariant::Bool(v)
    }
}
impl From<i8> for OleVariant {
    fn from(v: i8) -> Self {
        OleVariant::I1(v)
    }
}
impl From<i16> for OleVariant {
    fn from(v: i16) -> Self {
        OleVariant::I2(v)
    }
}
impl From<i32> for OleVariant {
    fn from(v: i32) -> Self {
        OleVariant::I4(v)
    }
}
impl From<i64> for OleVariant {
    fn from(v: i64) -> Self {
        OleVariant::I8(v)
    }
}
impl From<u8> for OleVariant {
    fn from(v: u8) -> Self {
        OleVariant::UI1(v)
    }
}
impl From<u16> for OleVariant {
    fn from(v: u16) -> Self {
        OleVariant::UI2(v)
    }
}
impl From<u32> for OleVariant {
    fn from(v: u32) -> Self {
        OleVariant::UI4(v)
    }
}
impl From<u64> for OleVariant {
    fn from(v: u64) -> Self {
        OleVariant::UI8(v)
    }
}
impl From<f32> for OleVariant {
    fn from(v: f32) -> Self {
        OleVariant::R4(v)
    }
}
impl From<f64> for OleVariant {
    fn from(v: f64) -> Self {
        OleVariant::R8(v)
    }
}
impl From<&str> for OleVariant {
    fn from(v: &str) -> Self {
        OleVariant::Bstr(v.to_owned())
    }
}
impl From<String> for OleVariant {
    fn from(v: String) -> Self {
        OleVariant::Bstr(v)
    }
}
impl<T: Into<OleVariant>> From<Vec<T>> for OleVariant {
    fn from(v: Vec<T>) -> Self {
        OleVariant::Array(v.into_iter().map(Into::into).collect())
    }
}

impl TryFrom<OleVariant> for i32 {
    type Error = Error;
    fn try_from(v: OleVariant) -> Result<Self> {
        match v.change_type(VT_I4)? {
            OleVariant::I4(n) => Ok(n),
            _ => Err(Error::Custom("failed to convert OleVariant to i32".into())),
        }
    }
}

impl TryFrom<OleVariant> for f64 {
    type Error = Error;
    fn try_from(v: OleVariant) -> Result<Self> {
        match v.change_type(VT_R8)? {
            OleVariant::R8(n) => Ok(n),
            _ => Err(Error::Custom("failed to convert OleVariant to f64".into())),
        }
    }
}

impl TryFrom<OleVariant> for bool {
    type Error = Error;
    fn try_from(v: OleVariant) -> Result<Self> {
        match v.change_type(VT_BOOL)? {
            OleVariant::Bool(b) => Ok(b),
            _ => Err(Error::Custom("failed to convert OleVariant to bool".into())),
        }
    }
}

impl TryFrom<OleVariant> for String {
    type Error = Error;
    fn try_from(v: OleVariant) -> Result<Self> {
        match v.change_type(VT_BSTR)? {
            OleVariant::Bstr(s) => Ok(s),
            _ => Err(Error::Custom("failed to convert OleVariant to String".into())),
        }
    }
}

unsafe fn safearray_to_olevariant(psa: *mut SAFEARRAY, vt_base: VARENUM) -> Result<OleVariant> {
    if psa.is_null() {
        return Ok(OleVariant::Array(vec![]));
    }
    let dim = unsafe { SafeArrayGetDim(psa) };
    if dim == 0 {
        return Ok(OleVariant::Array(vec![]));
    }
    let mut lb = vec![0i32; dim as usize];
    let mut ub = vec![0i32; dim as usize];
    for i in 0..dim {
        lb[i as usize] = unsafe { SafeArrayGetLBound(psa, i + 1)? };
        ub[i as usize] = unsafe { SafeArrayGetUBound(psa, i + 1)? };
    }
    unsafe { SafeArrayLock(psa)? };
    let res = unsafe { read_safearray_dim(psa, vt_base, &lb, &ub, 0, &mut vec![0i32; dim as usize]) };
    let _ = unsafe { SafeArrayUnlock(psa) };
    res
}

unsafe fn read_safearray_dim(
    psa: *mut SAFEARRAY,
    vt_base: VARENUM,
    lb: &[i32],
    ub: &[i32],
    axis: usize,
    indices: &mut [i32],
) -> Result<OleVariant> {
    let len = (ub[axis] - lb[axis] + 1).max(0) as usize;
    let mut items = Vec::with_capacity(len);
    for idx in lb[axis]..=ub[axis] {
        indices[axis] = idx;
        if axis + 1 < lb.len() {
            items.push(unsafe { read_safearray_dim(psa, vt_base, lb, ub, axis + 1, indices)? });
        } else {
            let mut elem_ptr: *mut c_void = ptr::null_mut();
            unsafe { SafeArrayPtrOfIndex(psa, indices.as_ptr(), &mut elem_ptr)? };
            items.push(unsafe { read_byref_ptr(vt_base, elem_ptr)? });
        }
    }
    Ok(OleVariant::Array(items))
}

unsafe fn read_byref_ptr(vt_base: VARENUM, ptr: *mut c_void) -> Result<OleVariant> {
    if ptr.is_null() {
        return Ok(OleVariant::Null);
    }
    unsafe {
        Ok(match vt_base {
            VT_EMPTY => OleVariant::Empty,
            VT_NULL => OleVariant::Null,
            VT_I1 => OleVariant::I1(*(ptr as *const i8)),
            VT_I2 => OleVariant::I2(*(ptr as *const i16)),
            VT_I4 | VT_INT => OleVariant::I4(*(ptr as *const i32)),
            VT_I8 => OleVariant::I8(*(ptr as *const i64)),
            VT_UI1 => OleVariant::UI1(*(ptr as *const u8)),
            VT_UI2 => OleVariant::UI2(*(ptr as *const u16)),
            VT_UI4 | VT_UINT => OleVariant::UI4(*(ptr as *const u32)),
            VT_UI8 => OleVariant::UI8(*(ptr as *const u64)),
            VT_R4 => OleVariant::R4(*(ptr as *const f32)),
            VT_R8 => OleVariant::R8(*(ptr as *const f64)),
            VT_BOOL => OleVariant::Bool((*(ptr as *const VARIANT_BOOL)).as_bool()),
            VT_BSTR => {
                let raw = *(ptr as *const *mut u16);
                if raw.is_null() {
                    OleVariant::Bstr(String::new())
                } else {
                    let len = *(raw.offset(-2) as *const u32) as usize / 2;
                    OleVariant::Bstr(String::from_utf16_lossy(std::slice::from_raw_parts(raw, len)))
                }
            }
            VT_DATE => OleVariant::Date(*(ptr as *const f64)),
            VT_CY => OleVariant::Cy((*(ptr as *const CY)).int64),
            VT_DECIMAL => OleVariant::Decimal(OleDecimal(*(ptr as *const DECIMAL))),
            VT_ERROR => OleVariant::Error(*(ptr as *const i32)),
            VT_DISPATCH => {
                let raw = *(ptr as *const *mut c_void);
                match IDispatch::from_raw_borrowed(&raw) {
                    Some(disp) => OleVariant::Dispatch(disp.clone()),
                    None => OleVariant::Null,
                }
            }
            VT_UNKNOWN => {
                let raw = *(ptr as *const *mut c_void);
                match IUnknown::from_raw_borrowed(&raw) {
                    Some(unk) => OleVariant::Unknown(unk.clone()),
                    None => OleVariant::Null,
                }
            }
            VT_VARIANT => OleVariant::try_from(&*(ptr as *const VARIANT))?,
            other => {
                return Err(Error::Custom(format!(
                    "unsupported byref VARIANT type: {}",
                    other.0
                )));
            }
        })
    }
}

impl TryFrom<&VARIANT> for OleVariant {
    type Error = Error;

    fn try_from(var: &VARIANT) -> Result<Self> {
        unsafe {
            let mut cur = var;
            let mut vt = cur.Anonymous.Anonymous.vt;
            while vt == VARENUM(VT_BYREF.0 | VT_VARIANT.0) {
                let next = cur.Anonymous.Anonymous.Anonymous.pvarVal;
                if next.is_null() {
                    return Ok(OleVariant::Null);
                }
                cur = &*next;
                vt = cur.Anonymous.Anonymous.vt;
            }

            let is_array = (vt.0 & VT_ARRAY.0) != 0;
            let is_byref = (vt.0 & VT_BYREF.0) != 0;
            let vt_base = VARENUM(vt.0 & VT_TYPEMASK.0);

            if is_array {
                let psa = if is_byref {
                    let pparray = cur.Anonymous.Anonymous.Anonymous.pparray;
                    if pparray.is_null() { ptr::null_mut() } else { *pparray }
                } else {
                    cur.Anonymous.Anonymous.Anonymous.parray
                };
                return safearray_to_olevariant(psa, vt_base);
            }

            if is_byref {
                return read_byref_ptr(vt_base, cur.Anonymous.Anonymous.Anonymous.byref);
            }

            let data = &cur.Anonymous.Anonymous.Anonymous;
            Ok(match vt_base {
                VT_EMPTY => OleVariant::Empty,
                VT_NULL => OleVariant::Null,
                VT_I1 => OleVariant::I1(data.cVal),
                VT_I2 => OleVariant::I2(data.iVal),
                VT_I4 | VT_INT => OleVariant::I4(data.lVal),
                VT_I8 => OleVariant::I8(data.llVal),
                VT_UI1 => OleVariant::UI1(data.bVal),
                VT_UI2 => OleVariant::UI2(data.uiVal),
                VT_UI4 | VT_UINT => OleVariant::UI4(data.ulVal),
                VT_UI8 => OleVariant::UI8(data.ullVal),
                VT_R4 => OleVariant::R4(data.fltVal),
                VT_R8 => OleVariant::R8(data.dblVal),
                VT_BOOL => OleVariant::Bool(data.boolVal.as_bool()),
                VT_BSTR => OleVariant::Bstr(String::try_from(&*data.bstrVal)?),
                VT_DATE => OleVariant::Date(data.date),
                VT_CY => OleVariant::Cy(data.cyVal.int64),
                VT_DECIMAL => OleVariant::Decimal(OleDecimal(cur.Anonymous.decVal)),
                VT_ERROR => OleVariant::Error(data.scode),
                VT_DISPATCH => match data.pdispVal.as_ref() {
                    Some(disp) => OleVariant::Dispatch(disp.clone()),
                    None => OleVariant::Null,
                },
                VT_UNKNOWN => match data.punkVal.as_ref() {
                    Some(unk) => OleVariant::Unknown(unk.clone()),
                    None => OleVariant::Null,
                },
                VT_RECORD => {
                    let rec = &data.Anonymous;
                    match rec.pRecInfo.as_ref() {
                        Some(info) => OleVariant::Record(OleRecordData::from_raw_borrowed(
                            info.clone(),
                            rec.pvRecord,
                        )?),
                        None => OleVariant::Null,
                    }
                }
                other => {
                    return Err(Error::Custom(format!(
                        "unsupported VARIANT type: {}",
                        other.0
                    )));
                }
            })
        }
    }
}

fn detect_rectangular_dims(items: &[OleVariant], dims: &mut Vec<u32>) -> bool {
    dims.push(items.len() as u32);
    if items.is_empty() {
        return true;
    }
    if let OleVariant::Array(first_sub) = &items[0] {
        let expected_len = first_sub.len();
        let mut sub_dims = Vec::new();
        if !detect_rectangular_dims(first_sub, &mut sub_dims) {
            return false;
        }
        for item in &items[1..] {
            let OleVariant::Array(sub) = item else {
                return false;
            };
            if sub.len() != expected_len {
                return false;
            }
            let mut other_dims = Vec::new();
            if !detect_rectangular_dims(sub, &mut other_dims) || other_dims != sub_dims {
                return false;
            }
        }
        dims.extend(sub_dims);
        true
    } else {
        items.iter().all(|v| !matches!(v, OleVariant::Array(_)))
    }
}

unsafe fn write_safearray_dim(
    psa: *mut SAFEARRAY,
    items: &[OleVariant],
    axis: usize,
    indices: &mut [i32],
) -> Result<()> {
    for (idx, item) in items.iter().enumerate() {
        indices[axis] = idx as i32;
        if axis + 1 < indices.len() {
            let OleVariant::Array(sub) = item else {
                return Err(Error::Custom("jagged array in multidimensional SAFEARRAY".into()));
            };
            unsafe { write_safearray_dim(psa, sub, axis + 1, indices)? };
        } else {
            let mut raw_var = VariantGuard::new(VARIANT::try_from(item)?);
            unsafe {
                SafeArrayPutElement(psa, indices.as_ptr(), raw_var.as_mut_ptr() as *const c_void)?
            };
        }
    }
    Ok(())
}

fn olevariant_slice_to_safearray(items: &[OleVariant]) -> Result<*mut SAFEARRAY> {
    let mut dims = Vec::new();
    let is_rect = detect_rectangular_dims(items, &mut dims);
    let bounds: Vec<SAFEARRAYBOUND> = if is_rect && dims.len() > 1 {
        dims.iter()
            .map(|&len| SAFEARRAYBOUND {
                cElements: len,
                lLbound: 0,
            })
            .collect()
    } else {
        vec![SAFEARRAYBOUND {
            cElements: items.len() as u32,
            lLbound: 0,
        }]
    };
    let psa = unsafe { SafeArrayCreate(VT_VARIANT, bounds.len() as u32, bounds.as_ptr()) };
    if psa.is_null() {
        return Err(WinError::from_hresult(HRESULT(-2147024882 /* E_OUTOFMEMORY */)).into());
    }
    let mut indices = vec![0i32; bounds.len()];
    if let Err(e) = unsafe { write_safearray_dim(psa, items, 0, &mut indices) } {
        let _ = unsafe { SafeArrayDestroy(psa) };
        return Err(e);
    }
    Ok(psa)
}

impl TryFrom<&OleVariant> for VARIANT {
    type Error = Error;

    fn try_from(val: &OleVariant) -> Result<Self> {
        let mut out = VARIANT::default();
        unsafe {
            let inner = &mut *out.Anonymous.Anonymous;
            match val {
                OleVariant::Empty => inner.vt = VT_EMPTY,
                OleVariant::Null => inner.vt = VT_NULL,
                OleVariant::I1(v) => {
                    inner.vt = VT_I1;
                    inner.Anonymous.cVal = *v;
                }
                OleVariant::I2(v) => {
                    inner.vt = VT_I2;
                    inner.Anonymous.iVal = *v;
                }
                OleVariant::I4(v) => {
                    inner.vt = VT_I4;
                    inner.Anonymous.lVal = *v;
                }
                OleVariant::I8(v) => {
                    inner.vt = VT_I8;
                    inner.Anonymous.llVal = *v;
                }
                OleVariant::UI1(v) => {
                    inner.vt = VT_UI1;
                    inner.Anonymous.bVal = *v;
                }
                OleVariant::UI2(v) => {
                    inner.vt = VT_UI2;
                    inner.Anonymous.uiVal = *v;
                }
                OleVariant::UI4(v) => {
                    inner.vt = VT_UI4;
                    inner.Anonymous.ulVal = *v;
                }
                OleVariant::UI8(v) => {
                    inner.vt = VT_UI8;
                    inner.Anonymous.ullVal = *v;
                }
                OleVariant::R4(v) => {
                    inner.vt = VT_R4;
                    inner.Anonymous.fltVal = *v;
                }
                OleVariant::R8(v) => {
                    inner.vt = VT_R8;
                    inner.Anonymous.dblVal = *v;
                }
                OleVariant::Bool(v) => {
                    inner.vt = VT_BOOL;
                    inner.Anonymous.boolVal = if *v { VARIANT_TRUE } else { VARIANT_FALSE };
                }
                OleVariant::Bstr(s) => {
                    inner.vt = VT_BSTR;
                    inner.Anonymous.bstrVal = ManuallyDrop::new(BSTR::from(s.as_str()));
                }
                OleVariant::Date(d) => {
                    inner.vt = VT_DATE;
                    inner.Anonymous.date = *d;
                }
                OleVariant::Cy(c) => {
                    inner.vt = VT_CY;
                    inner.Anonymous.cyVal = CY { int64: *c };
                }
                OleVariant::Decimal(dec) => {
                    out.Anonymous.decVal = dec.0;
                    (*out.Anonymous.Anonymous).vt = VT_DECIMAL;
                }
                OleVariant::Error(sc) => {
                    inner.vt = VT_ERROR;
                    inner.Anonymous.scode = *sc;
                }
                OleVariant::Dispatch(disp) => {
                    inner.vt = VT_DISPATCH;
                    inner.Anonymous.pdispVal = ManuallyDrop::new(Some(disp.clone()));
                }
                OleVariant::Unknown(unk) => {
                    inner.vt = VT_UNKNOWN;
                    inner.Anonymous.punkVal = ManuallyDrop::new(Some(unk.clone()));
                }
                OleVariant::Record(rec) => {
                    return VARIANT::try_from(rec);
                }
                OleVariant::Array(items) => {
                    let psa = olevariant_slice_to_safearray(items)?;
                    inner.vt = VARENUM(VT_ARRAY.0 | VT_VARIANT.0);
                    inner.Anonymous.parray = psa;
                }
            }
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::System::Variant::VariantClear;

    fn assert_roundtrip(val: OleVariant) {
        let mut raw = VARIANT::try_from(&val).unwrap();
        let back = OleVariant::try_from(&raw).unwrap();
        unsafe { VariantClear(&mut raw).unwrap() };
        assert_eq!(val, back);
    }

    #[test]
    fn test_variant_primitives_and_strings() {
        assert_roundtrip(OleVariant::Empty);
        assert_roundtrip(OleVariant::Null);
        assert_roundtrip(OleVariant::I1(-42));
        assert_roundtrip(OleVariant::I2(-1234));
        assert_roundtrip(OleVariant::I4(123_456));
        assert_roundtrip(OleVariant::I8(-9_876_543_210));
        assert_roundtrip(OleVariant::UI1(250));
        assert_roundtrip(OleVariant::UI2(65_000));
        assert_roundtrip(OleVariant::UI4(4_000_000_000));
        assert_roundtrip(OleVariant::UI8(18_000_000_000_000_000_000));
        assert_roundtrip(OleVariant::R4(3.5));
        assert_roundtrip(OleVariant::R8(123.456789));
        assert_roundtrip(OleVariant::Bool(true));
        assert_roundtrip(OleVariant::Bool(false));
        assert_roundtrip(OleVariant::Bstr(String::new()));
        assert_roundtrip(OleVariant::Bstr("Hello WIN32OLE".into()));
        assert_roundtrip(OleVariant::Date(45292.5));
        assert_roundtrip(OleVariant::Cy(123_450_000));
        assert_roundtrip(OleVariant::Error(-2147352567));
    }

    #[test]
    fn test_variant_decimal() {
        let mut dec = DECIMAL::default();
        dec.Anonymous1.Anonymous.scale = 2;
        dec.Anonymous2.Lo64 = 12345;
        assert_roundtrip(OleVariant::Decimal(OleDecimal(dec)));
    }

    #[test]
    fn test_variant_byref_and_nested_variant() {
        let mut target_i4: i32 = 99;
        let mut byref_i4 = VARIANT::default();
        unsafe {
            let inner = &mut *byref_i4.Anonymous.Anonymous;
            inner.vt = VARENUM(VT_BYREF.0 | VT_I4.0);
            inner.Anonymous.plVal = &mut target_i4;
        }
        assert_eq!(OleVariant::try_from(&byref_i4).unwrap(), OleVariant::I4(99));

        let mut inner = VARIANT::try_from(&OleVariant::Bstr("nested".into())).unwrap();
        let mut outer = VARIANT::default();
        unsafe {
            let outer_inner = &mut *outer.Anonymous.Anonymous;
            outer_inner.vt = VARENUM(VT_BYREF.0 | VT_VARIANT.0);
            outer_inner.Anonymous.pvarVal = &mut inner;
        }
        assert_eq!(
            OleVariant::try_from(&outer).unwrap(),
            OleVariant::Bstr("nested".into())
        );
        unsafe { VariantClear(&mut inner).unwrap() };
    }

    #[test]
    fn test_variant_1d_and_2d_safearray() {
        let arr = OleVariant::Array(vec![
            OleVariant::I4(10),
            OleVariant::Bstr("two".into()),
            OleVariant::Bool(true),
        ]);
        assert_roundtrip(arr);

        let bounds = [
            SAFEARRAYBOUND { cElements: 2, lLbound: 1 },
            SAFEARRAYBOUND { cElements: 3, lLbound: 1 },
        ];
        let psa = unsafe { SafeArrayCreate(VT_I4, 2, bounds.as_ptr()) };
        assert!(!psa.is_null());
        for r in 1..=2 {
            for c in 1..=3 {
                let mut val: i32 = r * 10 + c;
                let idx = [r, c];
                unsafe {
                    windows::Win32::System::Ole::SafeArrayPutElement(
                        psa,
                        idx.as_ptr(),
                        &mut val as *mut i32 as *mut c_void,
                    )
                    .unwrap();
                }
            }
        }
        let mut var_2d = VARIANT::default();
        unsafe {
            let inner = &mut *var_2d.Anonymous.Anonymous;
            inner.vt = VARENUM(VT_ARRAY.0 | VT_I4.0);
            inner.Anonymous.parray = psa;
        }
        let converted = OleVariant::try_from(&var_2d).unwrap();
        unsafe { VariantClear(&mut var_2d).unwrap() };
        assert_eq!(
            converted,
            OleVariant::Array(vec![
                OleVariant::Array(vec![OleVariant::I4(11), OleVariant::I4(12), OleVariant::I4(13)]),
                OleVariant::Array(vec![OleVariant::I4(21), OleVariant::I4(22), OleVariant::I4(23)]),
            ])
        );
    }

    #[test]
    fn test_variant_dispatch_roundtrip() {
        let ole = crate::OleData::new("Scripting.Dictionary", None, None).unwrap();
        let v = OleVariant::Dispatch(ole.as_raw().clone());
        let mut raw = VARIANT::try_from(&v).unwrap();
        let back = OleVariant::try_from(&raw).unwrap();
        unsafe { VariantClear(&mut raw).unwrap() };
        let back_ole = back.into_oledata().unwrap();
        assert!(back_ole.responds_to("Add"));
    }

    #[test]
    fn test_variant_change_type_and_extractors() {
        let s = OleVariant::from("12345");
        assert_eq!(s.change_type(VT_I4).unwrap(), OleVariant::I4(12345));
        assert_eq!(i32::try_from(OleVariant::from("987")).unwrap(), 987);
        assert_eq!(f64::try_from(OleVariant::from("3.25")).unwrap(), 3.25);
        assert!(bool::try_from(OleVariant::from(1i32)).unwrap());
        assert!(!bool::try_from(OleVariant::from(0i32)).unwrap());
        assert_eq!(String::try_from(OleVariant::from(42i32)).unwrap(), "42");
        assert!(OleVariant::from("not_a_number").change_type(VT_I4).is_err());
    }

    #[test]
    fn test_variant_array_indexing_and_ergonomic_from() {
        let mut matrix = OleVariant::from(vec![vec![10i32, 20], vec![30, 40]]);
        assert_eq!(matrix.get_element(&[1, 0]).unwrap(), &OleVariant::I4(30));
        matrix.set_element(&[1, 0], OleVariant::from(99i32)).unwrap();
        assert_eq!(matrix.get_element(&[1, 0]).unwrap(), &OleVariant::I4(99));
        assert!(matrix.get_element(&[5, 0]).is_err());
        assert!(OleVariant::I4(1).get_element(&[0]).is_err());

        let mut raw_2d = VARIANT::try_from(&matrix).unwrap();
        let psa = unsafe { raw_2d.Anonymous.Anonymous.Anonymous.parray };
        assert_eq!(unsafe { SafeArrayGetDim(psa) }, 2);
        let back = OleVariant::try_from(&raw_2d).unwrap();
        unsafe { VariantClear(&mut raw_2d).unwrap() };
        assert_eq!(back, matrix);
    }
}
