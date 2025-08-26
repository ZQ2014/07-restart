import {
  IConfirmService,
  IDialogService,
  INotificationService,
  type FRange,
  type IConfirmPartMethodOptions,
  type IDialogPartMethodOptions,
  type INotificationOptions,
} from "@univerjs/preset-sheets-core";
import {
  FUniver,
  ICommandService,
  ILogService,
  Injector,
  IUniverInstanceService,
  LifecycleService,
  LookUp,
  Univer,
  type DependencyIdentifier,
  type IDisposable,
  type IMessageProps,
  type Nullable,
} from "@univerjs/presets";

export type LogType = "console" | "univer";

export class JFUniver extends FUniver {
  //   private readonly _univer: Univer;
  //   private readonly _univerAPI: FUniver;
  //   private readonly _injector: Injector;
  //   private readonly _commandService: ICommandService;
  //   private readonly _univerInstanceService: IUniverInstanceService;
  //   private readonly _lifecycleService: LifecycleService;
  private readonly _logService: ILogService;

  private readonly logType: LogType = "console";

  constructor(univer: Univer /* , univerAPI: FUniver */) {
    const injector: Injector = univer.__getInjector();
    super(
      injector,
      injector.get(ICommandService),
      injector.get(IUniverInstanceService),
      injector.get(LifecycleService)
    );

    // univerAPI = FUniver.newAPI(univer)

    // this._univer = univer;
    // this._univerAPI = univerAPI;
    // this._injector = injector;
    this._logService = injector.get(ILogService);
  }

  get<T>(id: DependencyIdentifier<T>, lookUp?: LookUp): T {
    return this._injector.get(id, lookUp);
  }
  /**
   *
   * @param a1Notation
   * @returns
   * @example
   * ```typescript
   * const fWorksheet = univerAPI.getActiveWorkbook().getActiveSheet();
   * // Get range for cells A1:C3
   * const range = fWorksheet.getRange("A1:C3");
   * console.log(range);
   * // Get range for a single cell
   * const cell = fWorksheet.getRange("B2");
   * console.log(cell);
   * // Get range with sheet name
   * const sheetName = fWorksheet.getSheetName();
   * const rangeWithSheet = fWorksheet.getRange(`${sheetName}!A1:C3`);
   * console.log(rangeWithSheet);
   */
  getRange(a1Notation: string): Nullable<FRange> {
    const target = this.getActiveSheet();
    if (!target) return;
    const { worksheet } = target;
    worksheet.getRange(a1Notation);
  }

  /**
   * 打开一个对话框，不会默认重载onClose函数
   * @param dialog
   * @returns
   * @example
   *private readonly _dialogOpations: IDialogPartMethodOptions = {
    // The unique identifier for the dialog
    id: "DIALOG_OFFICAL_DEMO",

    title: { title: "header.title", label: COMPONENT_HELLO },
    children: { title: "children.ti\ntle", label: COMPONENT_LOADING }, // 无法换行
    // footer与默认的确认/取消按键冲突，优先级更高
    // footer: {
    //   title: "footer.title",
    //   label: COMPONENT_RANGE_LOADING,
    // },

    width: 300,
    // style: CSSProperties,
    // defaultPosition: {
    //   x: 10,
    //   y: 10,
    // },

    // draggable: true, // 是否允许拖动，默认false
    // mask: false, // 是否有蒙板，默认true
    // maskClosable: false, // 点击蒙板是否关闭，默认true

    // closable: false, // 是否显示“x”按键，默认true
    // keyboard: false, // ESC关闭，无效
    // destroyOnClose: true, // 无效
    // preservePositionOnDestroy: true, // 没看到啥效果

    onOpenChange: (open: boolean) => {
    },
    onClose: () => {
      // 使用IDialogService.open打开的dialog，必须添加此句，否则无法关闭
      this._dialogService.close("DIALOG_OFFICAL_DEMO");
    },
    showOk: true, // 默认false
    showCancel: true, // 默认false
    onOk: () => {
      // 使用IDialogService.open打开的dialog，必须添加此句，否则无法关闭
      this._dialogService.close("DIALOG_OFFICAL_DEMO");
    },
    onCancel: () => {
      // 使用IDialogService.open打开的dialog，必须添加此句，否则无法关闭
      this._dialogService.close("DIALOG_OFFICAL_DEMO");
    },
  };
   */
  openDialogDefault(dialog: IDialogPartMethodOptions): IDisposable {
    return this._injector.get(IDialogService).open(dialog);
  }

  closeDialog(id: string): void {
    this._injector.get(IDialogService).close(id);
  }
  /**
 * 
 * @param params 
 * @returns
 * @example 
 *  private readonly _confirmOpations: IConfirmPartMethodOptions = {
    // The unique identifier for the confirm
    id: "CONFIRM_OFFICAL_DEMO",

    title: { title: "header.title", label: COMPONENT_HELLO },
    children: { title: "children.title", label: COMPONENT_LOADING },

    width: 300,

    cancelText: "取消",
    confirmText: "确定",

    onConfirm: (result?: Record<string, any>) => {
      //TODO 不知道如何传参
      // 必须添加此句，否则无法关闭
      this._confirmService.close("CONFIRM_OFFICAL_DEMO");
    },
    onClose: (result?: Record<string, any>) => {
      //TODO 不知道如何传参
      // 必须添加此句，否则无法关闭
      this._confirmService.close("CONFIRM_OFFICAL_DEMO");
    },
  };
 */
  openConfirm(params: IConfirmPartMethodOptions): IDisposable {
    return this._injector.get(IConfirmService).open(params);
  }

  closeConfirm(id: string): void {
    this._injector.get(IConfirmService).close(id);
  }

  /**
 * 
 * @param params 
 * @returns 
 * @example 
 *  private readonly _notificationOpations: INotificationOptions = {
    title: "notification.title",
    content:
      "我可以换行吗？我可以换行吗？我可以换行吗？我可以换行吗？\n可以\n不可以",
    //  'success' | 'info' | 'warning' | 'error' | 'message' | 'loading' 
    type: "success",
    // 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right' | 'top-center' | 'bottom-center' 
    position: "top-right",
    // 持续时间 
    duration: 2000, // 毫秒
    // expand: true, // 无效
    // icon?: React.ReactNode;
    closable: false, // 默认true
  };
 */
  showNotification(params: INotificationOptions): IDisposable {
    return this._injector.get(INotificationService).show(params);
  }

  /**
   * 显示消息提示
   * @param options 提示参数
   * @returns 显示消息提示的组件
   * @example
   *private readonly _messageProps: IMessageProps = {
    id: MESSAGE_OFFICAL_DEMO,
    content: "message.content",
    // 'success' | 'info' | 'warning' | 'error' | 'loading' 
    type: MessageType.Success,
    // 持续时间 
    duration: 5000, // 毫秒
    onClose: () => {
      // 没被调用
      this._logService.log("[OfficalDemoService]", "message", "onClose");
    },
  };
   */
  // showMessage(options: IMessageProps): FUniver {
  //   return super.showMessage(options);
  // }

  debug(...args: any): void {
    if (this.logType === "univer") {
      this._logService.debug(...args);
    } else {
      console.debug(...args);
    }
  }

  log(...args: any): void {
    if (this.logType === "univer") {
      this._logService.log(...args);
    } else {
      console.log(...args);
    }
  }
  warn(...args: any): void {
    if (this.logType === "univer") {
      this._logService.warn(...args);
    } else {
      console.warn(...args);
    }
  }
  error(...args: any): void {
    if (this.logType === "univer") {
      this._logService.error(...args);
    } else {
      console.error(...args);
    }
  }
  deprecate(...args: any): void {
    if (this.logType === "univer") {
      this._logService.deprecate(...args);
    } else {
      console.error(...args);
    }
  }
}
