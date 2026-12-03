// SPDX-License-Identifier: MIT
#import <Foundation/Foundation.h>
#import <AppKit/AppKit.h>

static void fail(NSString *message) {
  [NSApplication sharedApplication];
  [NSApp activateIgnoringOtherApps:YES];
  NSAlert *alert = [[NSAlert alloc] init];
  alert.messageText = @"EX Office";
  alert.informativeText = message;
  [alert addButtonWithTitle:@"OK"];
  [alert runModal];
}
int main(int argc, const char *argv[]) {
  @autoreleasepool {
    NSBundle *launcher = NSBundle.mainBundle;
    NSString *kind = [launcher objectForInfoDictionaryKey:@"EXEditorKind"];
    NSSet *allowed = [NSSet setWithArray:@[@"writer", @"sheets", @"slides"]];
    if (!kind || ![allowed containsObject:kind]) return 2;
    NSURL *parent = [launcher.bundleURL URLByDeletingLastPathComponent];
    NSURL *sibling = [parent URLByAppendingPathComponent:@"Office EX.app" isDirectory:YES];
    NSURL *renamed = [parent URLByAppendingPathComponent:@"EX Office.app" isDirectory:YES];
    NSURL *enclosing = [[parent URLByDeletingLastPathComponent] URLByDeletingLastPathComponent];
    NSBundle *suite = nil;
    for (NSURL *path in @[sibling, renamed, enclosing]) {
      NSBundle *candidate = [NSBundle bundleWithURL:path];
      if ([candidate.bundleIdentifier isEqualToString:@"com.officex.preview"] &&
          [NSFileManager.defaultManager isExecutableFileAtPath:candidate.executablePath]) {
        suite = candidate;
        break;
      }
    }
    if (!suite) {
      fail(@"Install the EX Office suite next to its editor launchers.");
      return 1;
    }
    // Only known native file arguments, never arbitrary switches or a shell.
    NSMutableArray<NSString *> *arguments = [NSMutableArray arrayWithObject:[@"--ex-editor=" stringByAppendingString:kind]];
    NSSet *extensions = [NSSet setWithArray:@[@"doc",@"docx",@"xls",@"xlsx",@"ppt",@"pptx",@"pdf",@"oex"]];
    for (int i=1; i<argc && arguments.count<=32; i++) {
      NSString *path = [NSString stringWithUTF8String:argv[i]];
      if (path.isAbsolutePath && [extensions containsObject:path.pathExtension.lowercaseString]) [arguments addObject:path];
    }
    NSError *error = nil;
    NSTask *task = [[NSTask alloc] init];
    task.executableURL = suite.executableURL;
    task.arguments = arguments;
    if (![task launchAndReturnError:&error]) { fail(@"Unable to start the installed EX Office suite."); return 1; }
    return 0;
  }
}
