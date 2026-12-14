use std::{ops::Deref, ptr::NonNull};
use windows::Win32::System::{
    Com::{FUNCDESC, ITypeInfo, ITypeLib, TLIBATTR, TYPEATTR, VARDESC},
    Variant::{VARIANT, VariantClear},
};

pub struct TypeAttrGuard {
    typeinfo: ITypeInfo,
    ptr: NonNull<TYPEATTR>,
}

impl TypeAttrGuard {
    pub fn new(typeinfo: ITypeInfo) -> windows::core::Result<Self> {
        let raw = unsafe { typeinfo.GetTypeAttr()? };
        let ptr = NonNull::new(raw).ok_or_else(windows::core::Error::from_thread)?;
        Ok(Self { typeinfo, ptr })
    }
}

impl Deref for TypeAttrGuard {
    type Target = TYPEATTR;
    fn deref(&self) -> &Self::Target {
        unsafe { self.ptr.as_ref() }
    }
}

impl Drop for TypeAttrGuard {
    fn drop(&mut self) {
        unsafe { self.typeinfo.ReleaseTypeAttr(self.ptr.as_ptr()) };
    }
}

pub struct FuncDescGuard {
    typeinfo: ITypeInfo,
    ptr: NonNull<FUNCDESC>,
}

impl FuncDescGuard {
    pub fn new(typeinfo: ITypeInfo, index: u32) -> windows::core::Result<Self> {
        let raw = unsafe { typeinfo.GetFuncDesc(index)? };
        let ptr = NonNull::new(raw).ok_or_else(windows::core::Error::from_thread)?;
        Ok(Self { typeinfo, ptr })
    }


}

impl Deref for FuncDescGuard {
    type Target = FUNCDESC;
    fn deref(&self) -> &Self::Target {
        unsafe { self.ptr.as_ref() }
    }
}

impl Drop for FuncDescGuard {
    fn drop(&mut self) {
        unsafe { self.typeinfo.ReleaseFuncDesc(self.ptr.as_ptr()) };
    }
}

pub struct VarDescGuard {
    typeinfo: ITypeInfo,
    ptr: NonNull<VARDESC>,
}

impl VarDescGuard {
    pub fn new(typeinfo: ITypeInfo, index: u32) -> windows::core::Result<Self> {
        let raw = unsafe { typeinfo.GetVarDesc(index)? };
        let ptr = NonNull::new(raw).ok_or_else(windows::core::Error::from_thread)?;
        Ok(Self { typeinfo, ptr })
    }

    pub fn from_raw(typeinfo: ITypeInfo, ptr: NonNull<VARDESC>) -> Self {
        Self { typeinfo, ptr }
    }
}

impl Deref for VarDescGuard {
    type Target = VARDESC;
    fn deref(&self) -> &Self::Target {
        unsafe { self.ptr.as_ref() }
    }
}

impl Drop for VarDescGuard {
    fn drop(&mut self) {
        unsafe { self.typeinfo.ReleaseVarDesc(self.ptr.as_ptr()) };
    }
}

pub struct TLibAttrGuard {
    typelib: ITypeLib,
    ptr: NonNull<TLIBATTR>,
}

impl TLibAttrGuard {
    pub fn new(typelib: ITypeLib) -> windows::core::Result<Self> {
        let raw = unsafe { typelib.GetLibAttr()? };
        let ptr = NonNull::new(raw).ok_or_else(windows::core::Error::from_thread)?;
        Ok(Self { typelib, ptr })
    }
}

impl Deref for TLibAttrGuard {
    type Target = TLIBATTR;
    fn deref(&self) -> &Self::Target {
        unsafe { self.ptr.as_ref() }
    }
}

impl Drop for TLibAttrGuard {
    fn drop(&mut self) {
        unsafe { self.typelib.ReleaseTLibAttr(self.ptr.as_ptr()) };
    }
}

#[repr(transparent)]
pub struct VariantGuard(pub VARIANT);

impl VariantGuard {
    pub fn new(var: VARIANT) -> Self {
        Self(var)
    }

    pub fn as_mut_ptr(&mut self) -> *mut VARIANT {
        &mut self.0
    }
}

impl Deref for VariantGuard {
    type Target = VARIANT;
    fn deref(&self) -> &Self::Target {
        &self.0
    }
}

impl Drop for VariantGuard {
    fn drop(&mut self) {
        let _ = unsafe { VariantClear(&mut self.0) };
    }
}
