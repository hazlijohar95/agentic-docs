/** The logo: a page with a folded corner that is also the letter a. Drawn on whole pixels, so show it 16 by 20 or a multiple of that. */
export function Mark() {
  return (
    <svg className="logo" viewBox="0 0 16 20" width="16" height="20" aria-hidden="true">
      <path fill="currentColor" fillRule="evenodd" d="M0 0h11l5 5v15H0V8h13V6l-3-3H0zM3 11v6h10v-6z" />
    </svg>
  );
}
