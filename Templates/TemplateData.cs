using System.Collections.Generic;

namespace MSOfficeManager.Templates
{
    /// <summary>
    /// Template document - Шаблон заполнения документа
    /// </summary>
    public class TemplateData
    {
        /// <summary>
        /// Tables - Таблицы
        /// </summary>
        public IEnumerable<TemplateTable> Tables;

        /// <summary>
        /// Text shapes - Текстовые блоки (надписи) документа
        /// </summary>
        public IEnumerable<TemplateTextShape> TextShapes;

        /// <summary>
        /// Header text shapes - Текстовые блоки (надписи) верхних колонтитулов
        /// </summary>
        public IEnumerable<TemplateTextShape> HeaderTextShape;

        /// <summary>
        /// Footer text shapes -Текстовые блоки (надписи) нижних колонтитулов
        /// </summary>
        public IEnumerable<TemplateTextShape> FooterTextShapes;
    }
}
