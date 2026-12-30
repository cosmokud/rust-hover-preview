use std::path::Path;

use windows::core::{GUID, PCWSTR, VARIANT};
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoCreateInstance, IDispatch, CLSCTX_LOCAL_SERVER, DISPATCH_FLAGS,
    DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS, EXCEPINFO,
};

/// COM's fixed `DISPID_PROPERTYPUT` (-3): required in `rgdispidNamedArgs` for a property put.
const DISPID_PROPERTYPUT: i32 = -3;

// ------------------------------------------------------------ late binding (IDispatch)

/// Late-bound Office automation object: an `IDispatch` called by member name.
///
/// WHY: every Office app exposes `IDispatch`, so nothing here depends on a type library or a
/// per-version interface. `Object::call` drops parameter names `GetIDsOfNames` does not resolve
/// (versions differ on optional parameters); required parameters (document/workbook path) resolve
/// by name, and members whose parameter names do not resolve go through `Object::call_args`
/// positionally.
pub(super) struct Object(IDispatch);

impl Object {
    /// Create a local-server COM instance from a ProgID; `None` if the ProgID is unregistered or
    /// activation fails.
    pub(super) fn create(prog_id: &str) -> Option<Self> {
        let wide: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();
        let class = unsafe { CLSIDFromProgID(PCWSTR(wide.as_ptr())).ok()? };
        let dispatch: IDispatch = unsafe {
            CoCreateInstance(
                &class,
                None::<&windows::core::IUnknown>,
                CLSCTX_LOCAL_SERVER,
            )
            .ok()?
        };

        Some(Self(dispatch))
    }

    pub(super) fn from_variant(value: VARIANT) -> Option<Self> {
        Some(Self(IDispatch::try_from(&value).ok()?))
    }

    /// Dispatch id (DISPID) of member `name`; `None` when Office does not know the name.
    fn dispatch_id(&self, name: &str) -> Option<i32> {
        let wide = wide_string(name);
        let mut id = 0i32;

        unsafe {
            self.0
                .GetIDsOfNames(&GUID::zeroed(), &PCWSTR(wide.as_ptr()), 1, 0, &mut id)
                .ok()?;
        }

        Some(id)
    }

    /// Dispatch id of named parameter `parameter` of `member`, or `None` when Office does not know
    /// that parameter name.
    ///
    /// `GetIDsOfNames` takes the member name followed by its parameter names and returns one id per
    /// name; the parameter's id is `ids[1]`.
    fn parameter_dispatch_id(&self, member: &str, parameter: &str) -> Option<i32> {
        let member = wide_string(member);
        let parameter = wide_string(parameter);
        let names = [PCWSTR(member.as_ptr()), PCWSTR(parameter.as_ptr())];
        let mut ids = [0i32; 2];

        unsafe {
            self.0
                .GetIDsOfNames(&GUID::zeroed(), names.as_ptr(), 2, 0, ids.as_mut_ptr())
                .ok()?;
        }

        Some(ids[1])
    }

    fn invoke(
        &self,
        name: &str,
        member: i32,
        flags: DISPATCH_FLAGS,
        values: &mut [VARIANT],
        ids: &mut [i32],
    ) -> Option<VARIANT> {
        let params = DISPPARAMS {
            rgvarg: if values.is_empty() {
                std::ptr::null_mut()
            } else {
                values.as_mut_ptr()
            },
            rgdispidNamedArgs: if ids.is_empty() {
                std::ptr::null_mut()
            } else {
                ids.as_mut_ptr()
            },
            cArgs: values.len() as u32,
            cNamedArgs: ids.len() as u32,
        };
        let mut result = VARIANT::new();
        // GOTCHA: a failed automation call returns `DISP_E_EXCEPTION`; the reason is in `EXCEPINFO`
        // (`pExceptionInfo`), not in the HRESULT.
        let mut exception = EXCEPINFO::default();

        let outcome = unsafe {
            self.0.Invoke(
                member,
                &GUID::zeroed(),
                0,
                flags,
                &params,
                Some(&mut result),
                Some(&mut exception),
                None,
            )
        };

        // Record the reason in the thread-local `LAST_FAILURE` (one string per failed call), read
        // by `last_failure` in the ignored probes in `src/engines/office_render/tests.rs`.
        if let Err(error) = &outcome {
            record_failure(name, error, &exception);
        }

        outcome.ok()?;
        Some(result)
    }

    /// Read a property by name (`DISPATCH_PROPERTYGET`).
    pub(super) fn value(&self, name: &str) -> Option<VARIANT> {
        let member = self.dispatch_id(name)?;
        self.invoke(name, member, DISPATCH_PROPERTYGET, &mut [], &mut [])
    }

    /// Item `index` of a collection, as VBA's `Slides(1)` reaches it.
    ///
    /// GOTCHA: some collections expose `Item` as a property, others as a method (PowerPoint's
    /// `Slides`); `DISPATCH_PROPERTYGET | DISPATCH_METHOD` is answered by both, while asking for a
    /// property alone returns "member not found".
    pub(super) fn item(&self, index: i32) -> Option<Self> {
        let member = self.dispatch_id("Item")?;
        let mut values = [VARIANT::from(index)];
        let value = self.invoke(
            "Item",
            member,
            DISPATCH_PROPERTYGET | DISPATCH_METHOD,
            &mut values,
            &mut [],
        )?;

        Self::from_variant(value)
    }

    /// Invoke `name` with positional arguments in the order written here.
    ///
    /// CONTRACT: `args` are reversed into `DISPPARAMS.rgvarg` (COM passes positional arguments
    /// right-to-left). Reaches members whose parameter names do not resolve via `GetIDsOfNames`
    /// (e.g. `Resize`, `CopyPicture` in `src/engines/office_render/renderers.rs`; `Range` in
    /// `src/engines/office_render/tests.rs`).
    pub(super) fn call_args(&self, name: &str, args: &[VARIANT]) -> Option<VARIANT> {
        let member = self.dispatch_id(name)?;
        let mut values: Vec<VARIANT> = args.iter().rev().cloned().collect();

        self.invoke(
            name,
            member,
            DISPATCH_PROPERTYGET | DISPATCH_METHOD,
            &mut values,
            &mut [],
        )
    }

    /// Read an object-valued property and wrap its `IDispatch`.
    pub(super) fn member(&self, name: &str) -> Option<Self> {
        Self::from_variant(self.value(name)?)
    }

    /// Set a property; `DISPID_PROPERTYPUT` rides in `rgdispidNamedArgs` or `Invoke` rejects the put.
    pub(super) fn set(&self, name: &str, value: VARIANT) -> Option<()> {
        let member = self.dispatch_id(name)?;
        let mut values = [value];
        let mut ids = [DISPID_PROPERTYPUT];

        self.invoke(name, member, DISPATCH_PROPERTYPUT, &mut values, &mut ids)?;
        Some(())
    }

    /// Invoke a method with named arguments.
    ///
    /// CONTRACT: parameter names `GetIDsOfNames` does not resolve are skipped (`ids` and `values`
    /// stay parallel), so an optional parameter unknown to the installed Office does not fail the
    /// call.
    pub(super) fn call(&self, name: &str, args: &[(&str, VARIANT)]) -> Option<VARIANT> {
        let member = self.dispatch_id(name)?;

        let mut values: Vec<VARIANT> = Vec::with_capacity(args.len());
        let mut ids: Vec<i32> = Vec::with_capacity(args.len());
        for (parameter, value) in args {
            let Some(id) = self.parameter_dispatch_id(name, parameter) else {
                continue;
            };
            ids.push(id);
            values.push(value.clone());
        }

        self.invoke(name, member, DISPATCH_METHOD, &mut values, &mut ids)
    }
}

fn wide_string(value: &str) -> Vec<u16> {
    value.encode_utf16().chain(std::iter::once(0)).collect()
}

/// `VARIANT` holding `path` as a `BSTR` (lossy UTF-16 conversion).
pub(super) fn path_variant(path: &Path) -> VARIANT {
    VARIANT::from(path.to_string_lossy().as_ref())
}

thread_local! {
    /// Last failed automation call on this worker thread (`name: 0xHRESULT detail`).
    ///
    /// WHY kept in production: a render that produces no page is otherwise silent (the worker only
    /// backs the file off via `src/engines/office_render/worker.rs::remember_failure`, whose
    /// `Failure` holds version metadata only). The ignored probes in
    /// `src/engines/office_render/tests.rs` print `last_failure()` to name the call and reason.
    /// Thread-local because COM automation objects are apartment-thread-bound.
    static LAST_FAILURE: std::cell::RefCell<Option<String>> =
        const { std::cell::RefCell::new(None) };
}

fn record_failure(name: &str, error: &windows::core::Error, exception: &EXCEPINFO) {
    // GOTCHA: the reason is in `EXCEPINFO.bstrDescription`; the HRESULT alone is only
    // `DISP_E_EXCEPTION`. Format `name: 0xHRESULT message — description` (description omitted if
    // empty).
    let description = exception.bstrDescription.to_string();
    let detail = if description.is_empty() {
        error.message()
    } else {
        format!("{} — {description}", error.message())
    };

    LAST_FAILURE.with(|slot| {
        *slot.borrow_mut() = Some(format!("{name}: 0x{:08X} {detail}", error.code().0));
    });
}

/// Test-only read of `LAST_FAILURE`: `name: 0xHRESULT detail` for the last failed call.
/// Callers: probe diagnostics in `src/engines/office_render/tests.rs`.
#[cfg(test)]
pub(super) fn last_failure() -> Option<String> {
    LAST_FAILURE.with(|slot| slot.borrow().clone())
}
