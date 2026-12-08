// Violations for scripts/control-reason-lint.test.ts: each element carries a
// gated control's reason in `title`. The rule reports exactly seven.
type ControlProps = {
  "aria-disabled"?: boolean;
  disabled?: boolean;
  title?: string;
};

const Control = (props: ControlProps) => <button type="button" {...props} />;

export const ReasonInTitle = ({
  held,
  reason,
  name,
}: {
  held: boolean;
  reason: string;
  name: string;
}) => (
  <>
    <Control aria-disabled title={reason} />
    <button type="button" aria-disabled="true" title={`${name}\n${reason}`} />
    <Control disabled={held} title={held ? reason : name} />
    <button type="button" disabled={held} title={(held && reason) || name} />
    <Control {...{ "aria-disabled": true, title: reason }} />
    <Control aria-disabled {...(held ? { title: reason } : {})} />
    <Control disabled title={name} {...{ title: held ? reason : name }} />
  </>
);
