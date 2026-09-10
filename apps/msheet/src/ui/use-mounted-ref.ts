import {useEffect, useRef} from "react";

/** Guards asynchronous host callbacks after their view unmounts. */
export function useMountedRef() {
  const mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  return mounted;
}
