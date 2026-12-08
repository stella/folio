// Clean fixture for scripts/control-reason-lint.test.ts: a gated control's
// reason goes to `disabledReason` or a hint, and a natively disabled
// control's `title` is its name, so the rule reports nothing here.
type ControlProps = {
  "aria-disabled"?: true;
  disabled?: boolean;
  disabledReason?: string;
  title?: string;
};

const Control = (props: ControlProps) => (
  <button
    type="button"
    aria-disabled={props["aria-disabled"]}
    disabled={props.disabled}
  />
);

export const ReasonOutsideTitle = ({
  canUndo,
  gated,
  reason,
  name,
}: {
  canUndo: boolean;
  gated: boolean;
  reason: string;
  name: string;
}) => (
  <>
    <Control aria-disabled disabledReason={reason} />
    <Control disabled={!canUndo} title={name} />
    <button type="button" title={name} />
    <Control disabled={!canUndo} title={name ?? reason} />
    <Control {...{ disabled: !canUndo, title: name }} />
    <Control disabled {...{ title: gated ? reason : name }} title={name} />
    <Control
      {...(gated
        ? { "aria-disabled": true, disabledReason: reason }
        : { title: name })}
    />
  </>
);
