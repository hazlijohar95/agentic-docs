//! Names that exist only while a formula runs: LET variables and LAMBDA parameters.

use std::sync::Arc;

use duke_sheets_core::CellError;

use crate::array::{from_stored, Grid, View};
use crate::ast::FormulaExpr;
use crate::error::FormulaResult;
use crate::evaluator::{evaluate, EvaluationContext, FormulaValue};

/// Deepest nesting of named formulas and LAMBDA calls. Each level uses native
/// stack, which is small in WebAssembly.
const MAX_DEPTH: u32 = 64;

/// A function value: `LAMBDA(x, x*2)`, or a built-in passed by name as in `BYROW(range, SUM)`.
#[derive(Debug, Clone, PartialEq)]
pub struct Lambda {
    params: Vec<Param>,
    body: Body,
    /// The names in scope where the LAMBDA was written.
    captured: Vec<Binding>,
}

#[derive(Debug, Clone, PartialEq)]
enum Body {
    Formula(FormulaExpr),
    BuiltIn(String),
}

#[derive(Debug, Clone, PartialEq)]
struct Param {
    name: String,
    optional: bool,
}

/// A name and its value.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Binding {
    name: String,
    value: FormulaValue,
    /// An optional parameter the caller left out.
    omitted: bool,
}

impl Binding {
    fn new(name: &str, value: FormulaValue) -> Self {
        Self {
            name: name.to_string(),
            value,
            omitted: false,
        }
    }
}

/// The bindings of one LET or call, inside those of the formula around it.
#[derive(Clone, Copy)]
pub(crate) struct Scope<'a> {
    bindings: &'a [Binding],
    outer: Option<&'a Scope<'a>>,
}

impl<'a> EvaluationContext<'a> {
    fn binding(&self, name: &str) -> Option<&'a Binding> {
        let mut scope = self.scope;
        while let Some(Scope { bindings, outer }) = scope {
            let found = bindings
                .iter()
                .rev()
                .find(|b| b.name.eq_ignore_ascii_case(name));
            if found.is_some() {
                return found;
            }
            scope = *outer;
        }
        None
    }

    /// The value a LET or LAMBDA gave to `name`.
    pub(crate) fn local(&self, name: &str) -> Option<&'a FormulaValue> {
        self.binding(name).map(|binding| &binding.value)
    }

    /// One level further into named formulas or LAMBDA calls, or `None` at the limit.
    pub(crate) fn deeper(&self) -> Option<EvaluationContext<'a>> {
        (self.depth < MAX_DEPTH).then(|| EvaluationContext {
            depth: self.depth + 1,
            ..*self
        })
    }

    /// The same workbook and cell, without the local names of the calling formula.
    pub(crate) fn without_locals(&self) -> EvaluationContext<'a> {
        EvaluationContext {
            scope: None,
            ..*self
        }
    }
}

/// What the registry lists for LET, LAMBDA, MAP and the like. They read names and
/// formulas, so the evaluator runs them itself; values alone are not enough.
pub(crate) fn takes_formulas(
    _args: &[FormulaValue],
    _ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    Ok(FormulaValue::Error(CellError::Value))
}

/// `LET(name, value, ..., result)`: each value may use the names before it.
pub(crate) fn evaluate_let(
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    match args {
        [result] => evaluate(result, ctx),
        [FormulaExpr::NameRef(name), value, rest @ ..] if !rest.is_empty() => {
            let bindings = [Binding::new(name, evaluate(value, ctx)?)];
            let scope = Scope {
                bindings: &bindings,
                outer: ctx.scope,
            };
            evaluate_let(
                rest,
                &EvaluationContext {
                    scope: Some(&scope),
                    ..*ctx
                },
            )
        }
        _ => Ok(FormulaValue::Error(CellError::Value)),
    }
}

/// `LAMBDA(parameter, ..., body)`. `[parameter]` may be left out by the caller.
pub(crate) fn evaluate_lambda(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaValue {
    let Some((body, params)) = args.split_last() else {
        return FormulaValue::Error(CellError::Value);
    };
    let params: Option<Vec<Param>> = params
        .iter()
        .map(|param| match param {
            FormulaExpr::NameRef(name) => Some((name, false)),
            FormulaExpr::StructuredRef(reference) if reference.table.is_none() => {
                reference.column.as_ref().map(|name| (name, true))
            }
            _ => None,
        })
        .map(|param| {
            param.map(|(name, optional)| Param {
                name: name.clone(),
                optional,
            })
        })
        .collect();
    let Some(params) = params else {
        return FormulaValue::Error(CellError::Value);
    };

    let mut captured = Vec::new();
    let mut scope = ctx.scope;
    while let Some(Scope { bindings, outer }) = scope {
        // Lookup runs from the end, so inner names go last.
        captured.splice(0..0, bindings.iter().cloned());
        scope = *outer;
    }
    FormulaValue::Lambda(Arc::new(Lambda {
        params,
        body: Body::Formula(body.clone()),
        captured,
    }))
}

impl Lambda {
    pub(crate) fn built_in(name: &str) -> Self {
        Self {
            params: Vec::new(),
            body: Body::BuiltIn(name.to_uppercase()),
            captured: Vec::new(),
        }
    }

    /// Call with values. Too many or too few arguments give `#VALUE!`.
    pub(crate) fn call(
        &self,
        args: Vec<FormulaValue>,
        ctx: &EvaluationContext,
    ) -> FormulaResult<FormulaValue> {
        let Some(ctx) = ctx.deeper() else {
            return Ok(FormulaValue::Error(CellError::Num));
        };
        let captured = Scope {
            bindings: &self.captured,
            outer: None,
        };
        match &self.body {
            Body::Formula(body) => {
                if args.len() > self.params.len()
                    || self.params[args.len()..]
                        .iter()
                        .any(|param| !param.optional)
                {
                    return Ok(FormulaValue::Error(CellError::Value));
                }
                let mut args = args.into_iter();
                let bindings: Vec<Binding> = self
                    .params
                    .iter()
                    .map(|param| {
                        let value = args.next();
                        Binding {
                            name: param.name.clone(),
                            omitted: value.is_none(),
                            value: value.unwrap_or(FormulaValue::Empty),
                        }
                    })
                    .collect();
                let scope = Scope {
                    bindings: &bindings,
                    outer: Some(&captured),
                };
                evaluate(
                    body,
                    &EvaluationContext {
                        scope: Some(&scope),
                        ..ctx
                    },
                )
            }
            Body::BuiltIn(name) => {
                let names: Vec<String> = (0..args.len())
                    .map(|index| format!("\u{1}{index}"))
                    .collect();
                let exprs = names.iter().cloned().map(FormulaExpr::NameRef).collect();
                let bindings: Vec<Binding> = names
                    .iter()
                    .zip(args)
                    .map(|(name, value)| Binding::new(name, value))
                    .collect();
                let scope = Scope {
                    bindings: &bindings,
                    outer: None,
                };
                let call = FormulaExpr::Function {
                    name: name.clone(),
                    args: exprs,
                };
                evaluate(
                    &call,
                    &EvaluationContext {
                        scope: Some(&scope),
                        ..ctx
                    },
                )
            }
        }
    }

    /// Call where the result must be a single value; an array there is `#CALC!`.
    fn call_for_cell(
        &self,
        args: Vec<FormulaValue>,
        ctx: &EvaluationContext,
    ) -> FormulaResult<FormulaValue> {
        let result = self.call(args, ctx)?;
        let view = View::new(&result);
        Ok(match (&result, view.dims()) {
            (FormulaValue::Lambda(_), _) => FormulaValue::Error(CellError::Calc),
            (_, (1, 1)) => view.at(0, 0).clone(),
            _ => FormulaValue::Error(CellError::Calc),
        })
    }
}

/// `ISOMITTED(parameter)`.
pub(crate) fn evaluate_is_omitted(arg: &FormulaExpr, ctx: &EvaluationContext) -> FormulaValue {
    match arg {
        FormulaExpr::NameRef(name) => match ctx.binding(name) {
            Some(binding) => FormulaValue::Boolean(binding.omitted),
            None => FormulaValue::Error(CellError::Name),
        },
        _ => FormulaValue::Boolean(false),
    }
}

/// MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY. The last argument is the function.
pub(crate) fn evaluate_with_lambda(
    name: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let mut values = Vec::with_capacity(args.len());
    for arg in args {
        let value = evaluate(arg, ctx)?;
        values.push(match value {
            FormulaValue::Sparse(array) => array.expand(),
            value => value,
        });
    }
    let lambda = match values.pop() {
        Some(FormulaValue::Lambda(lambda)) => lambda,
        Some(FormulaValue::Error(error)) => return Ok(FormulaValue::Error(error)),
        _ => return Ok(FormulaValue::Error(CellError::Value)),
    };
    if let [FormulaValue::Error(error), ..] = values[..] {
        if name != "MAP" {
            return Ok(FormulaValue::Error(error));
        }
    }
    let views: Vec<View> = values.iter().map(View::new).collect();
    let cell = |view: &View, row: usize, col: usize| view.at(row, col).clone();

    let (rows, cols) = match name {
        "MAKEARRAY" => {
            let size = |view: &View| {
                view.at(0, 0)
                    .as_number()
                    .filter(|n| *n >= 1.0)
                    .map(|n| n as usize)
            };
            match (size(&views[0]), size(&views[1])) {
                (Some(rows), Some(cols)) if rows.saturating_mul(cols) <= 1_048_576 => (rows, cols),
                (Some(_), Some(_)) => return Ok(FormulaValue::Error(CellError::Num)),
                _ => return Ok(FormulaValue::Error(CellError::Value)),
            }
        }
        "MAP" => {
            let dims = views[0].dims();
            if views.iter().any(|view| view.dims() != dims) {
                return Ok(FormulaValue::Error(CellError::Value));
            }
            dims
        }
        "REDUCE" | "SCAN" => views[1].dims(),
        "BYROW" => (views[0].rows, 1),
        _ => (1, views[0].cols),
    };

    let mut total = values.first().cloned().unwrap_or(FormulaValue::Empty);
    let mut data = Vec::with_capacity(rows);
    for row in 0..rows {
        let mut line = Vec::with_capacity(cols);
        for col in 0..cols {
            line.push(match name {
                "MAKEARRAY" => {
                    let index = |n: usize| FormulaValue::Number((n + 1) as f64);
                    lambda.call_for_cell(vec![index(row), index(col)], ctx)?
                }
                "MAP" => lambda
                    .call_for_cell(views.iter().map(|view| cell(view, row, col)).collect(), ctx)?,
                "REDUCE" => {
                    total = lambda.call(vec![total, cell(&views[1], row, col)], ctx)?;
                    continue;
                }
                "SCAN" => {
                    total = lambda.call_for_cell(vec![total, cell(&views[1], row, col)], ctx)?;
                    total.clone()
                }
                "BYROW" => {
                    let line = (0..views[0].cols)
                        .map(|col| cell(&views[0], row, col))
                        .collect();
                    lambda.call_for_cell(vec![array(vec![line])], ctx)?
                }
                _ => {
                    let line = (0..views[0].rows)
                        .map(|row| vec![cell(&views[0], row, col)])
                        .collect();
                    lambda.call_for_cell(vec![array(line)], ctx)?
                }
            });
        }
        data.push(line);
    }
    if name == "REDUCE" {
        return Ok(total);
    }
    Ok(from_stored(data, rows, cols, None))
}

fn array(data: Vec<Vec<FormulaValue>>) -> FormulaValue {
    FormulaValue::Array {
        data: Grid::from(data),
        source: None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn eval(formula: &str) -> FormulaValue {
        let formula = crate::parser::parse_formula(formula).unwrap();
        evaluate(&formula, &EvaluationContext::simple()).unwrap()
    }

    #[test]
    fn names_reach_their_own_formula_only() {
        assert_eq!(eval("=LET(x,5,SUM(x,1))"), FormulaValue::Number(6.0));
        assert_eq!(
            eval("=LET(x,1,y,x+1,LET(x,10,x+y))"),
            FormulaValue::Number(12.0)
        );
        assert_eq!(eval("=LET(x,1,2)+x"), FormulaValue::Error(CellError::Name));
        assert_eq!(
            eval("=LET(\"x\",5,6)"),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn a_lambda_keeps_the_names_it_was_written_with() {
        assert_eq!(
            eval("=LET(rate,2,f,LAMBDA(x,x*rate),rate,100,f(3))"),
            FormulaValue::Number(6.0)
        );
        assert_eq!(
            eval("=LAMBDA(x,LAMBDA(y,x-y))(10)(4)"),
            FormulaValue::Number(6.0)
        );
    }

    #[test]
    fn missing_and_extra_arguments() {
        assert_eq!(
            eval("=LAMBDA(x,y,x+y)(1)"),
            FormulaValue::Error(CellError::Value)
        );
        assert_eq!(
            eval("=LAMBDA(x,x)(1,2)"),
            FormulaValue::Error(CellError::Value)
        );
        assert_eq!(
            eval("=LAMBDA(x,[y],IF(ISOMITTED(y),x,y))(7)"),
            FormulaValue::Number(7.0)
        );
    }

    #[test]
    fn endless_recursion_ends_in_an_error() {
        // A function that calls itself without a stopping condition.
        assert_eq!(
            eval("=LET(f,LAMBDA(f,f(f)),f(f))"),
            FormulaValue::Error(CellError::Num)
        );
    }

    #[test]
    fn array_helpers() {
        assert_eq!(
            eval("=SUM(MAP({1,2,3},LAMBDA(x,x^2)))"),
            FormulaValue::Number(14.0)
        );
        assert_eq!(
            eval("=REDUCE(0,{1,2,3},LAMBDA(a,b,a+b))"),
            FormulaValue::Number(6.0)
        );
        assert_eq!(
            eval("=SUM(BYROW({1,2;3,4},SUM))"),
            FormulaValue::Number(10.0)
        );
        assert_eq!(
            eval("=SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))"),
            FormulaValue::Number(18.0)
        );
        // One cell has room for one value.
        assert_eq!(
            View::new(&eval("=BYROW({1,2;3,4},LAMBDA(r,r))")).at(0, 0),
            &FormulaValue::Error(CellError::Calc)
        );
    }
}
