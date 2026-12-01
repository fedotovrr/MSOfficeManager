using System;

namespace MSOfficeManager.Templates
{
    /// <summary>
    /// Шаблон заполнения текстового блока (надписи)
    /// </summary>
    public class TemplateTextShape
    {
        /// <summary>
        /// Template value - Значение шаблона
        /// </summary>
        public string Value;

        /// <summary>
        /// Function identify by shape name - Функция идентификации по имени блока
        /// </summary>
        public Func<string, bool> IdentifyByName { get; private set; }

        /// <summary>
        /// Function identify by shape text content - Функция идентификации по тексту
        /// </summary>
        public Func<string, bool> IdentifyByContent { get; private set; }


        /// <summary>
        /// Template fill - Шаблон заполнения текстового блока (надписи)
        /// </summary>
        /// <param name="value">значение шаблона</param>
        /// <param name="identifyByContent">функция идентификации по содержимому блока</param>
        /// <param name="identifyByName">функция идентификации по имени блока</param>
        public TemplateTextShape(string value, Func<string, bool> identifyByContent, Func<string, bool> identifyByName = null)
        {
            Value = value;
            IdentifyByContent = identifyByContent;
            IdentifyByName = identifyByName;
        }

        /// <summary>
        /// Значение шаблона
        /// </summary>
        public virtual string GetValue()
        {
            return Value;
        }
    }
}
