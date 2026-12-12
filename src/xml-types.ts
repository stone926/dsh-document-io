export interface XmlFailures {
  corrupt(message: string): never;
  tooLarge(message: string): never;
}
