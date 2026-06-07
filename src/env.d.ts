/* eslint-disable @typescript-eslint/no-explicit-any */
/// <reference types="@rsbuild/core/types" />

/**
 * Imports the SVG file as a React component.
 * @requires [@rsbuild/plugin-svgr](https://npmjs.com/package/@rsbuild/plugin-svgr)
 */
declare module '*.svg?react' {
  import type React from 'react';
  const ReactComponent: React.FunctionComponent<React.SVGProps<SVGSVGElement>>;
  export default ReactComponent;
}

interface Window {
  DocsAPI?: {
    DocEditor: {
      new (id: string, config: any): any;
      version: () => string;
    };
  };
  editor?: any;
}
