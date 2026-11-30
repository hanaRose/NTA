import * as React from 'react';
import styles from './Rail.module.scss';
import { IRailProps } from './IRailProps';
import { RouteEngine } from '../engine/RouteEngine';

export default function Rail(props: IRailProps): React.ReactElement<IRailProps> {
  const anchorRef = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    if (props.isEditMode || !anchorRef.current) {
      return undefined;
    }
    const engine = new RouteEngine({
      startEl: anchorRef.current,
      layerClassName: styles.layer,
      gutter: props.gutter,
      hideBelowPx: props.hideBelowPx,
      scrollSelector: props.scrollSelector,
      reduceMotion: window.matchMedia('(prefers-reduced-motion: reduce)').matches
    });
    engine.start();
    return () => engine.dispose();
  }, [props.isEditMode, props.gutter, props.hideBelowPx, props.scrollSelector]);

  if (props.isEditMode) {
    return <div className={styles.editNote}>{props.editModeNote}</div>;
  }
  // In view mode the web part itself takes no space; the route is drawn by the engine into its own layer.
  return <div ref={anchorRef} className={styles.anchor} aria-hidden="true" />;
}
