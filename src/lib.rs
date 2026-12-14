use crate::error::Result;
use oledata::reg_get_val;
use std::sync::LazyLock;
use windows::core::HSTRING;
use windows_registry::{CLASSES_ROOT, LOCAL_MACHINE};

pub mod error;
mod oledata;
pub mod oleeventdata;
mod olemethoddata;
mod oleparamdata;
pub mod olerecorddata;
mod oletypedata;
mod oletypelibdata;
mod olevariabledata;
pub(crate) mod types;
mod util;
pub mod variant;

#[macro_export]
macro_rules! ole_args {
    ($($arg:expr),* $(,)?) => {
        &[$($crate::variant::OleVariant::from($arg)),*]
    };
}

pub use {
    oledata::{OleData, OleEnumIter},
    olemethoddata::{InvokeKind, OleMethodData},
    oleparamdata::OleParamData,
    olerecorddata::OleRecordData,
    oletypedata::{OleTypeData, OleTypeKind},
    oletypelibdata::{OleTypeLibData, oletypelib_from_guid},
    olevariabledata::OleVariableData,
    util::{init_runtime, ole_initialized},
    variant::OleVariant,
};

static G_RUNNING_NANO: LazyLock<bool> = LazyLock::new(|| {
    let hsubkey =
        LOCAL_MACHINE.open("SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion\\Server\\ServerLevels");
    if let Ok(hsubkey) = hsubkey {
        let result = hsubkey.get_string("NanoServer");
        if result.is_ok() {
            return true;
        }
    }
    false
});

fn read_subkey_or_val(key: &windows_registry::Key, name: &str) -> Option<String> {
    match key.open(name) {
        Ok(subkey) => unsafe { reg_get_val(&subkey, None).ok() },
        Err(_) => unsafe { reg_get_val(key, &HSTRING::from(name)).ok() },
    }
}

pub fn progids() -> Result<Vec<String>> {
    let hclsids = CLASSES_ROOT.open("CLSID")?;
    let mut progids = vec![];

    for clsid in hclsids.keys()? {
        if let Ok(hclsid) = hclsids.open(&clsid) {
            progids.extend(read_subkey_or_val(&hclsid, "ProgID"));
            progids.extend(read_subkey_or_val(&hclsid, "VersionIndependentProgID"));
        }
    }
    Ok(progids)
}

pub fn typelibs() -> Result<Vec<Result<OleTypeLibData>>> {
    let htypelib = CLASSES_ROOT.open("TypeLib")?;
    let mut typelibs = vec![];

    let guid_iter = htypelib.keys()?;
    for guid in guid_iter {
        let hguid = htypelib.open(&guid);
        if let Ok(hguid) = hguid {
            let version_iter = hguid.keys()?;
            for version in version_iter {
                let hversion = hguid.open(&version);
                if let Ok(hversion) = hversion {
                    let name = hversion.get_string("");
                    let name = if let Ok(name) = name {
                        Ok(name)
                    } else {
                        hversion.get_string(&version)
                    };
                    if let Ok(name) = name {
                        let typelib = oletypelib_from_guid(&guid, &version);
                        if let Ok(typelib) = typelib {
                            typelibs.push(OleTypeLibData::make(typelib, name));
                        }
                    }
                }
            }
        } else {
            continue;
        }
    }

    Ok(typelibs)
}
